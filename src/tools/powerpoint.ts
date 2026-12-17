/* global PowerPoint */

import {
  AnyToolSpec,
  HostToolset,
  Requirement,
  RequirementCheck,
  ToolArgumentError,
  clip,
  defineTool,
  optionalBoolean,
  requireInteger,
  requireString,
  undoPartial,
} from "./common";
import { SlideParagraph, layoutSlideText, parseSlideText } from "./slideText";
import {
  SEARCH_OPTION_PROPERTIES,
  SearchOptions,
  findMatches,
  parseSearchOptions,
  parseSearchText,
} from "./textSearch";

export type PowerPointRun = <T>(
  batch: (context: PowerPoint.RequestContext) => Promise<T>
) => Promise<T>;

/** Shapes, positions, text frames and fonts. */
const PPT_1_4: Requirement = { set: "PowerPointApi", version: "1.4" };
/** Selected slides. */
const PPT_1_5: Requirement = { set: "PowerPointApi", version: "1.5" };

/** Optional abilities used inside tools when the running PowerPoint has them. */
export interface PowerPointFeatures {
  /** Placeholder types (title, body...), PowerPointApi 1.8. Without them, position and size decide. */
  placeholderTypes: boolean;
  /** Moving slides, PowerPointApi 1.8. Without it, new slides go at the end. */
  moveSlides: boolean;
  /** Paragraph indent levels for sub-bullets, PowerPointApi 1.10. Without them, levels flatten. */
  indentLevels: boolean;
}

export function powerPointFeatures(isSupported: RequirementCheck): PowerPointFeatures {
  const check = (version: string) => {
    try {
      return isSupported("PowerPointApi", version);
    } catch {
      return false;
    }
  };
  return { placeholderTypes: check("1.8"), moveSlides: check("1.8"), indentLevels: check("1.10") };
}

const TEXT_SHAPE_TYPES = new Set(["GeometricShape", "TextBox", "Placeholder", "Callout"]);
const TITLE_TYPES = new Set(["Title", "CenterTitle", "VerticalTitle"]);
const BODY_TYPES = new Set(["Body", "Content", "VerticalBody", "VerticalContent"]);
const SNIPPET_CHARS = 120;
const MAX_NEW_SLIDES = 20;
const NO_FEATURES: PowerPointFeatures = {
  placeholderTypes: false,
  moveSlides: false,
  indentLevels: false,
};
const CODE_FONT = "Consolas";

export const SLIDE_TEXT_HELP =
  'Text format: one paragraph per line; "- " starts a bullet, indented by two spaces per sub-level; "1. " starts a numbered line; **bold** and *italic* work inside a line.';

const SLIDE_NUMBERS = "Slides are numbered from 1, as list_slides shows them.";

export interface ShapeInfo {
  id: string;
  name: string;
  type: string;
  /** Placeholder type, such as "Title" or "Body", when PowerPoint reports it. */
  placeholder?: string;
  left: number;
  top: number;
  width: number;
  height: number;
  /** Text, for shapes that hold text. */
  text?: string;
}

function plural(count: number, word: string): string {
  return `${count} ${word}${count === 1 ? "" : "s"}`;
}

/** PowerPoint separates paragraphs with \r and lines with \v; tools show both as \n. */
function plainText(text: string): string {
  return text.replace(/\r\n?|\v/g, "\n");
}

/** Text of each shape that can hold text; undefined for the others. */
async function loadTexts(
  context: PowerPoint.RequestContext,
  shapes: PowerPoint.Shape[]
): Promise<Array<string | undefined>> {
  const texts: Array<string | undefined> = shapes.map(() => undefined);
  const candidates = shapes
    .map((shape, index) => ({ shape, index }))
    .filter(({ shape }) => TEXT_SHAPE_TYPES.has(String(shape.type)));

  // Fast path: every text range in one round trip.
  try {
    const ranges = candidates.map(({ shape, index }) => ({
      index,
      range: shape.textFrame.textRange,
    }));
    ranges.forEach(({ range }) => range.load("text"));
    await context.sync();
    for (const { index, range } of ranges) texts[index] = plainText(range.text);
    return texts;
  } catch {
    // One shape without a text frame fails the whole batch; read them one by one instead.
  }
  for (const { shape, index } of candidates) {
    try {
      const range = shape.textFrame.textRange;
      range.load("text");
      // eslint-disable-next-line office-addins/no-context-sync-in-loop
      await context.sync();
      texts[index] = plainText(range.text);
    } catch {
      // this shape has no text frame on this platform; skip it
    }
  }
  return texts;
}

/** Placeholder type of each placeholder shape, when the feature is available. */
async function loadPlaceholderTypes(
  context: PowerPoint.RequestContext,
  shapes: PowerPoint.Shape[],
  features: PowerPointFeatures
): Promise<Array<string | undefined>> {
  const types: Array<string | undefined> = shapes.map(() => undefined);
  if (!features.placeholderTypes) return types;
  try {
    const formats = shapes.map((shape) =>
      String(shape.type) === "Placeholder" ? shape.placeholderFormat.load("type") : null
    );
    await context.sync();
    formats.forEach((format, index) => {
      if (format) types[index] = String(format.type);
    });
  } catch {
    // Placeholder types unavailable here: callers fall back on position and size.
  }
  return types;
}

/** Loads the shapes of several slides or layouts with their geometry, and optionally their text. */
async function describeMany(
  context: PowerPoint.RequestContext,
  collections: PowerPoint.ShapeCollection[],
  features: PowerPointFeatures,
  withText = true
): Promise<Array<{ shapes: PowerPoint.Shape[]; infos: ShapeInfo[] }>> {
  for (const collection of collections) {
    collection.load("items/id,items/name,items/type,items/left,items/top,items/width,items/height");
  }
  await context.sync();
  const groups = collections.map((collection) => collection.items);
  const all = groups.flat();
  const texts = withText ? await loadTexts(context, all) : [];
  const placeholders = await loadPlaceholderTypes(context, all, features);
  let offset = 0;
  return groups.map((shapes) => {
    const infos = shapes.map((shape, i) => ({
      id: shape.id,
      name: shape.name,
      type: String(shape.type),
      ...(placeholders[offset + i] !== undefined ? { placeholder: placeholders[offset + i] } : {}),
      left: Math.round(shape.left),
      top: Math.round(shape.top),
      width: Math.round(shape.width),
      height: Math.round(shape.height),
      ...(texts[offset + i] !== undefined ? { text: texts[offset + i] } : {}),
    }));
    offset += shapes.length;
    return { shapes, infos };
  });
}

async function describeShapes(
  context: PowerPoint.RequestContext,
  collection: PowerPoint.ShapeCollection,
  features: PowerPointFeatures
): Promise<{ shapes: PowerPoint.Shape[]; infos: ShapeInfo[] }> {
  return (await describeMany(context, [collection], features))[0];
}

/**
 * Finds the title and body placeholders among shapes. With placeholder types this is exact; without
 * them, the title is the highest placeholder and the body the largest other one, ignoring the thin
 * footer, date and slide number strips at the bottom. A body no larger than the title is taken for
 * a subtitle, as on title slides.
 */
export function classifyPlaceholders(infos: ShapeInfo[]): {
  title?: number;
  body?: number;
  /** True when the body found is a subtitle (title slides). */
  subtitle?: boolean;
} {
  const indexes = infos.map((_, index) => index).filter((i) => infos[i].type === "Placeholder");
  if (indexes.some((i) => infos[i].placeholder !== undefined)) {
    const title = indexes.find((i) => TITLE_TYPES.has(infos[i].placeholder ?? ""));
    const body = indexes.find((i) => BODY_TYPES.has(infos[i].placeholder ?? ""));
    const subtitle = indexes.find((i) => infos[i].placeholder === "Subtitle");
    return {
      title,
      body: body ?? subtitle,
      ...(body === undefined && subtitle !== undefined ? { subtitle: true } : {}),
    };
  }
  const bottom = Math.max(0, ...indexes.map((i) => infos[i].top + infos[i].height));
  const main = indexes.filter(
    (i) => !(infos[i].height < bottom * 0.12 && infos[i].top > bottom * 0.75)
  );
  if (main.length === 0) return {};
  const title = main.reduce((best, i) =>
    infos[i].top < infos[best].top ||
    (infos[i].top === infos[best].top && infos[i].width > infos[best].width)
      ? i
      : best
  );
  const area = (i: number) => infos[i].width * infos[i].height;
  const rest = main.filter((i) => i !== title);
  const body =
    rest.length === 0 ? undefined : rest.reduce((best, i) => (area(i) > area(best) ? i : best));
  return {
    title,
    body,
    ...(body !== undefined && area(body) <= area(title) ? { subtitle: true } : {}),
  };
}

export interface LayoutInfo {
  id: string;
  name: string;
  masterId: string;
  master: string;
  title: boolean;
  /** The main text placeholder: a body (bullets) or a subtitle. */
  body: "body" | "subtitle" | "none";
  /** Number of slides that use the layout. */
  usedBy: number;
}

interface LayoutCatalog {
  layouts: LayoutInfo[];
  masterCount: number;
  /** Master of the last slide, where new slides look for their layout first. */
  masterId?: string;
  slideCount: number;
}

async function loadLayouts(
  context: PowerPoint.RequestContext,
  features: PowerPointFeatures
): Promise<LayoutCatalog> {
  const masters = context.presentation.slideMasters;
  masters.load("items/id,items/name");
  const slides = context.presentation.slides;
  slides.load("items/layout/id,items/slideMaster/id");
  await context.sync();
  for (const master of masters.items) master.layouts.load("items/id,items/name");
  await context.sync();
  const entries = masters.items.flatMap((master) =>
    master.layouts.items.map((layout) => ({ master, layout }))
  );
  const described = await describeMany(
    context,
    entries.map(({ layout }) => layout.shapes),
    features,
    false
  );
  const layouts = entries.map(({ master, layout }, index) => {
    const roles = classifyPlaceholders(described[index].infos);
    const body: LayoutInfo["body"] =
      roles.body === undefined ? "none" : roles.subtitle ? "subtitle" : "body";
    return {
      id: layout.id,
      name: layout.name,
      masterId: master.id,
      master: master.name,
      title: roles.title !== undefined,
      body,
      usedBy: slides.items.filter((slide) => slide.layout.id === layout.id).length,
    };
  });
  const last = slides.items[slides.items.length - 1];
  return {
    layouts,
    masterCount: masters.items.length,
    masterId: last ? last.slideMaster.id : masters.items[0]?.id,
    slideCount: slides.items.length,
  };
}

/** Finds a layout by name (case ignored), in the current master first. */
function findLayout(catalog: LayoutCatalog, name: string): LayoutInfo {
  const wanted = name.trim().toLowerCase();
  const matches = catalog.layouts.filter((layout) => layout.name.trim().toLowerCase() === wanted);
  if (matches.length === 0) {
    const names = [...new Set(catalog.layouts.map((layout) => `"${layout.name}"`))].join(", ");
    throw new Error(
      `There is no layout named "${name}". Layouts: ${names || "none"}. Call list_layouts for details.`
    );
  }
  return matches.find((layout) => layout.masterId === catalog.masterId) ?? matches[0];
}

/**
 * Picks a layout for a slide that names none: one with a title and a body for a slide with body
 * text, one with only a title otherwise; among those, the one the deck uses most.
 */
function defaultLayout(catalog: LayoutCatalog, needsBody: boolean): LayoutInfo | undefined {
  const current = catalog.layouts.filter((layout) => layout.masterId === catalog.masterId);
  const pool = current.length > 0 ? current : catalog.layouts;
  const tiers: Array<(layout: LayoutInfo) => boolean> = needsBody
    ? [
        (layout) => layout.title && layout.body === "body",
        (layout) => layout.body === "body",
        (layout) => layout.title && layout.body === "subtitle",
      ]
    : [(layout) => layout.title && layout.body === "none", (layout) => layout.title];
  for (const test of tiers) {
    const matching = pool.filter(test);
    if (matching.length > 0) {
      return matching.reduce((best, layout) => (layout.usedBy > best.usedBy ? layout : best));
    }
  }
  return undefined;
}

interface NewSlide {
  layout?: string;
  title: string;
  body: string;
}

function chooseLayout(catalog: LayoutCatalog, slide: NewSlide): LayoutInfo | undefined {
  return slide.layout !== undefined
    ? findLayout(catalog, slide.layout)
    : defaultLayout(catalog, slide.body.trim() !== "");
}

function parseNewSlides(raw: Record<string, unknown>): NewSlide[] {
  const list = raw.slides;
  if (!Array.isArray(list) || list.length === 0) {
    throw new ToolArgumentError('"slides" must be a non-empty array.');
  }
  if (list.length > MAX_NEW_SLIDES) {
    throw new ToolArgumentError(`At most ${MAX_NEW_SLIDES} slides can be added in one call.`);
  }
  return list.map((item, index) => {
    if (typeof item !== "object" || item === null || Array.isArray(item)) {
      throw new ToolArgumentError(`slides[${index}] must be an object.`);
    }
    const entry = item as Record<string, unknown>;
    const text = (key: string) => {
      const value = entry[key];
      if (value === undefined || value === null) return "";
      if (typeof value !== "string") {
        throw new ToolArgumentError(`slides[${index}].${key} must be a string.`);
      }
      return value;
    };
    const layout = text("layout").trim();
    const slide = { title: text("title"), body: text("body"), ...(layout ? { layout } : {}) };
    if (!layout && slide.title.trim() === "" && slide.body.trim() === "") {
      throw new ToolArgumentError(`slides[${index}] needs a title, a body or a layout.`);
    }
    return slide;
  });
}

/**
 * Replaces the text of a text range with slide paragraphs: bullets on or off per paragraph, bold,
 * italic and code spans, and sub-levels when the running PowerPoint supports them.
 */
async function writeShapeText(
  context: PowerPoint.RequestContext,
  range: PowerPoint.TextRange,
  paragraphs: SlideParagraph[],
  features: PowerPointFeatures
): Promise<void> {
  const layout = layoutSlideText(paragraphs);
  range.text = layout.text;
  for (const paragraph of layout.paragraphs) {
    if (paragraph.length === 0) continue;
    const format = range.getSubstring(paragraph.start, paragraph.length).paragraphFormat;
    format.bulletFormat.visible = paragraph.bullet;
  }
  // Only switch formatting on: switching it off would override the placeholder's own style.
  for (const span of layout.spans) {
    const font = range.getSubstring(span.start, span.length).font;
    if (span.bold) font.bold = true;
    if (span.italic) font.italic = true;
    if (span.code) font.name = CODE_FONT;
  }
  if (features.indentLevels && layout.paragraphs.some((paragraph) => paragraph.level > 0)) {
    // The API does not say whether levels count from 0 or 1: the first paragraph is always a
    // top-level one, so its level is the base.
    const first = layout.paragraphs[0];
    const base = range.getSubstring(first.start, Math.max(first.length, 1)).paragraphFormat;
    base.load("indentLevel");
    await context.sync();
    const baseLevel = typeof base.indentLevel === "number" ? base.indentLevel : 0;
    for (const paragraph of layout.paragraphs) {
      if (paragraph.length === 0) continue;
      range.getSubstring(paragraph.start, paragraph.length).paragraphFormat.indentLevel =
        baseLevel + paragraph.level;
    }
  }
}

async function loadSlides(context: PowerPoint.RequestContext): Promise<PowerPoint.Slide[]> {
  const slides = context.presentation.slides;
  slides.load("items/id");
  await context.sync();
  return slides.items;
}

function pickSlide(slides: PowerPoint.Slide[], slideIndex: number): PowerPoint.Slide {
  const slide = slides[slideIndex - 1];
  if (!slide) {
    throw new Error(
      `There is no slide ${slideIndex}; the presentation has ${plural(slides.length, "slide")}.`
    );
  }
  return slide;
}

async function loadShape(
  context: PowerPoint.RequestContext,
  slideIndex: number,
  shapeId: string
): Promise<{ shape: PowerPoint.Shape; label: string; basis: string }> {
  const slide = pickSlide(await loadSlides(context), slideIndex);
  const shape = slide.shapes.getItemOrNullObject(shapeId);
  shape.load("id,name,type");
  await context.sync();
  if (shape.isNullObject) {
    throw new Error(
      `Slide ${slideIndex} has no shape with id "${shapeId}". Call read_slide to get the shape ids.`
    );
  }
  return {
    shape,
    label: `Slide ${slideIndex}, shape "${shape.name}"`,
    basis: `slide ${slide.id}, shape ${shape.id}`,
  };
}

async function shapeText(
  context: PowerPoint.RequestContext,
  shape: PowerPoint.Shape
): Promise<string | undefined> {
  return (await loadTexts(context, [shape]))[0];
}

/** Non-empty text of each text shape of a slide, for the selection and the slide list. */
async function slideTexts(
  context: PowerPoint.RequestContext,
  slide: PowerPoint.Slide
): Promise<Array<{ name: string; text: string }>> {
  const shapes = slide.shapes;
  shapes.load("items/id,items/name,items/type");
  await context.sync();
  const texts = await loadTexts(context, shapes.items);
  return shapes.items
    .map((shape, index) => ({ name: shape.name, text: texts[index] ?? "" }))
    .filter((shape) => shape.text.trim() !== "");
}

/**
 * Deletes the slides that a failed add_slides call added, so that no blank slides stay behind.
 * New slides are added at the end and moved only at the last step: until they are known by id,
 * they are the slides past the original count.
 */
async function removeAddedSlides(
  context: PowerPoint.RequestContext,
  created: PowerPoint.Slide[] | undefined,
  slideCount: number
): Promise<void> {
  try {
    const added = created ?? (await loadSlides(context)).slice(slideCount);
    await undoPartial(context, () => added.forEach((slide) => slide.delete()));
  } catch {
    // Nothing more can be removed.
  }
}

/** Slide ids stay the same when slides move: previews use them to tell whether a slide moved. */
function slideIds(slides: PowerPoint.Slide[]): string {
  return slides.map((slide) => slide.id).join(", ");
}

function slideSummary(texts: Array<{ text: string }>): string {
  const joined = texts.map((t) => t.text.replace(/\s+/g, " ").trim()).join(" | ");
  return joined.length > SNIPPET_CHARS ? `${joined.slice(0, SNIPPET_CHARS)}…` : joined;
}

function parseText(
  raw: Record<string, unknown>,
  key: string
): { text: string; paragraphs: SlideParagraph[] } {
  const text = requireString(raw, key, { allowEmpty: true });
  return { text, paragraphs: parseSlideText(text) };
}

function parseShapeId(raw: Record<string, unknown>): string {
  return requireString(raw, "shapeId").trim();
}

const ALIGNMENTS = {
  left: "Left",
  center: "Center",
  right: "Right",
  justify: "Justify",
} as const;
type Alignment = keyof typeof ALIGNMENTS;

interface ShapeTextFormat {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  /** Points. */
  size?: number;
  /** "#RRGGBB". */
  color?: string;
  font?: string;
  align?: Alignment;
}

function parseNumber(raw: Record<string, unknown>, key: string, min: number, max: number): number {
  const value = raw[key];
  if (typeof value !== "number" || !Number.isFinite(value) || value < min || value > max) {
    throw new ToolArgumentError(`"${key}" must be a number from ${min} to ${max}.`);
  }
  return value;
}

const has = (raw: Record<string, unknown>, key: string) =>
  raw[key] !== undefined && raw[key] !== null;

function parseShapeTextFormat(raw: Record<string, unknown>): ShapeTextFormat {
  const format: ShapeTextFormat = {};
  for (const key of ["bold", "italic", "underline"] as const) {
    if (has(raw, key)) format[key] = optionalBoolean(raw, key, false);
  }
  if (has(raw, "size")) format.size = parseNumber(raw, "size", 1, 400);
  if (has(raw, "color")) {
    const color = requireString(raw, "color");
    if (!/^#[0-9a-f]{6}$/i.test(color)) {
      throw new ToolArgumentError('"color" must be a hex colour such as "#C00000".');
    }
    format.color = color.toUpperCase();
  }
  if (has(raw, "font")) {
    const font = requireString(raw, "font").trim();
    if (font.length > 64) throw new ToolArgumentError('"font" must be a font name.');
    format.font = font;
  }
  if (has(raw, "align")) {
    const align = requireString(raw, "align").toLowerCase();
    if (!(align in ALIGNMENTS)) {
      throw new ToolArgumentError(`"align" must be one of ${Object.keys(ALIGNMENTS).join(", ")}.`);
    }
    format.align = align as Alignment;
  }
  if (Object.keys(format).length === 0) {
    throw new ToolArgumentError("Give at least one format to apply.");
  }
  return format;
}

function describeShapeFormat(format: ShapeTextFormat): string {
  const parts: string[] = [];
  const flag = (value: boolean | undefined, name: string) => {
    if (value !== undefined) parts.push(value ? name : `not ${name}`);
  };
  flag(format.bold, "bold");
  flag(format.italic, "italic");
  flag(format.underline, "underlined");
  if (format.size !== undefined) parts.push(`${format.size} pt`);
  if (format.color) parts.push(`colour ${format.color}`);
  if (format.font) parts.push(`font ${format.font}`);
  if (format.align) parts.push(format.align === "center" ? "centred" : `aligned ${format.align}`);
  return parts.join(", ");
}

function applyShapeFormat(range: PowerPoint.TextRange, format: ShapeTextFormat): void {
  const font = range.font;
  if (format.bold !== undefined) font.bold = format.bold;
  if (format.italic !== undefined) font.italic = format.italic;
  if (format.underline !== undefined) font.underline = format.underline ? "Single" : "None";
  if (format.size !== undefined) font.size = format.size;
  if (format.color) font.color = format.color;
  if (format.font) font.name = format.font;
  if (format.align) range.paragraphFormat.horizontalAlignment = ALIGNMENTS[format.align];
}

interface ShapeTextTarget extends SearchOptions {
  slideIndex: number;
  shapeId: string;
  /** A text inside the shape; the whole text when absent. */
  find?: string;
  occurrence?: number;
}

function parseShapeTextTarget(raw: Record<string, unknown>): ShapeTextTarget {
  const target = {
    slideIndex: requireInteger(raw, "slideIndex", 1),
    shapeId: parseShapeId(raw),
    ...parseSearchOptions(raw),
  };
  if (!has(raw, "find")) {
    if (has(raw, "occurrence")) throw new ToolArgumentError('"occurrence" needs "find".');
    return target;
  }
  return {
    ...target,
    find: parseSearchText(raw, "find"),
    ...(has(raw, "occurrence") ? { occurrence: requireInteger(raw, "occurrence", 1) } : {}),
  };
}

/** The text ranges a format applies to, with a label for the confirmation card. */
async function resolveShapeText(
  context: PowerPoint.RequestContext,
  target: ShapeTextTarget
): Promise<{ ranges: PowerPoint.TextRange[]; label: string; text: string; basis: string }> {
  const { shape, label, basis } = await loadShape(context, target.slideIndex, target.shapeId);
  let range: PowerPoint.TextRange;
  try {
    range = shape.textFrame.textRange;
    range.load("text");
    await context.sync();
  } catch {
    throw new Error(`${label} cannot hold text.`);
  }
  const text = range.text;
  if (target.find === undefined) return { ranges: [range], label, text: plainText(text), basis };
  const matches = findMatches(text, target.find, target);
  if (matches.length === 0) throw new Error(`${label} does not contain "${target.find}".`);
  let picked = matches;
  let where = matches.length === 1 ? "" : ` (all ${matches.length} occurrences)`;
  if (target.occurrence !== undefined) {
    const match = matches[target.occurrence - 1];
    if (!match) {
      throw new Error(
        `${label} contains "${target.find}" ${plural(matches.length, "time")}, not ${target.occurrence}.`
      );
    }
    picked = [match];
    where = ` (occurrence ${target.occurrence})`;
  }
  return {
    ranges: picked.map((match) => range.getSubstring(match.start, match.end - match.start)),
    label: `${label}, "${target.find}"${where}`,
    text: target.find,
    basis,
  };
}

const BOX_LIMIT = 5000;
const DEFAULT_BOX = { left: 60, top: 120, width: 600, height: 200 };

function parseBoxGeometry(raw: Record<string, unknown>): typeof DEFAULT_BOX {
  const box = { ...DEFAULT_BOX };
  for (const key of ["left", "top"] as const) {
    if (has(raw, key)) box[key] = parseNumber(raw, key, 0, BOX_LIMIT);
  }
  for (const key of ["width", "height"] as const) {
    if (has(raw, key)) box[key] = parseNumber(raw, key, 1, BOX_LIMIT);
  }
  return box;
}

interface TextBoxStyle {
  geometry: { left: number; top: number; width: number; height: number };
  size: number;
  bold?: boolean;
}

/** Text boxes for slides whose layout lacks a title or body placeholder. */
const TITLE_BOX: TextBoxStyle = {
  geometry: { left: 40, top: 30, width: 880, height: 70 },
  size: 32,
  bold: true,
};
const BODY_BOX: TextBoxStyle = {
  geometry: { left: 40, top: 120, width: 880, height: 380 },
  size: 20,
};

/** Checks where new slides go and returns the number of slides before them. */
function checkPosition(afterSlide: number | undefined, slideCount: number): number {
  if (afterSlide === undefined) return slideCount;
  if (afterSlide > slideCount) {
    throw new Error(
      `There is no slide ${afterSlide}; the presentation has ${plural(slideCount, "slide")}.`
    );
  }
  return afterSlide;
}

const SLIDE_INDEX = { type: "integer", minimum: 1, description: "Slide number, from 1." };
const SHAPE_ID = { type: "string", description: "Shape id, as read_slide returns it." };

export function createPowerPointTools(
  run: PowerPointRun,
  features: PowerPointFeatures = NO_FEATURES
): AnyToolSpec[] {
  const getSelectedSlideText = defineTool<Record<string, never>>({
    name: "get_selected_slide_text",
    description:
      "Returns the number and the text of each shape of the currently selected slide(s).",
    parameters: { type: "object", properties: {}, additionalProperties: false },
    kind: "read",
    requires: PPT_1_5,
    parse: () => ({}),
    execute: () =>
      run(async (context) => {
        const ids = (await loadSlides(context)).map((slide) => slide.id);
        const selected = context.presentation.getSelectedSlides();
        selected.load("items/id");
        await context.sync();
        const slides = [];
        for (const slide of selected.items) {
          slides.push({
            slideIndex: ids.indexOf(slide.id) + 1,
            shapes: await slideTexts(context, slide),
          });
        }
        return { slides };
      }),
  });

  const listSlides = defineTool<Record<string, never>>({
    name: "list_slides",
    description:
      "Lists the slides of the presentation with their number, layout and the beginning of their text.",
    parameters: { type: "object", properties: {}, additionalProperties: false },
    kind: "read",
    requires: PPT_1_4,
    parse: () => ({}),
    execute: () =>
      run(async (context) => {
        const slides = context.presentation.slides;
        slides.load("items/id,items/layout/name");
        await context.sync();
        const list = [];
        for (const [i, slide] of slides.items.entries()) {
          list.push({
            slideIndex: i + 1,
            layout: slide.layout.name,
            text: slideSummary(await slideTexts(context, slide)),
          });
        }
        return { count: list.length, slides: list };
      }),
  });

  const readSlide = defineTool<{ slideIndex: number }>({
    name: "read_slide",
    description: `Returns every shape of a slide: id, name, type, placeholder type when known, role (title or body), position and size in points, and text. ${SLIDE_NUMBERS} Use the ids with set_shape_text, format_shape_text and delete_shape.`,
    parameters: {
      type: "object",
      properties: { slideIndex: SLIDE_INDEX },
      required: ["slideIndex"],
      additionalProperties: false,
    },
    kind: "read",
    requires: PPT_1_4,
    parse: (raw) => ({ slideIndex: requireInteger(raw, "slideIndex", 1) }),
    execute: ({ slideIndex }) =>
      run(async (context) => {
        const slide = pickSlide(await loadSlides(context), slideIndex);
        slide.layout.load("name");
        const { infos } = await describeShapes(context, slide.shapes, features);
        const { title, body } = classifyPlaceholders(infos);
        return {
          slideIndex,
          layout: slide.layout.name,
          shapes: infos.map((info, index) => ({
            ...info,
            ...(index === title ? { role: "title" } : index === body ? { role: "body" } : {}),
          })),
        };
      }),
  });

  const setShapeText = defineTool<{
    slideIndex: number;
    shapeId: string;
    text: string;
    paragraphs: SlideParagraph[];
  }>({
    name: "set_shape_text",
    description: `Replaces the text of a shape (a title, a body placeholder, a text box). ${SLIDE_NUMBERS} ${SLIDE_TEXT_HELP}`,
    parameters: {
      type: "object",
      properties: {
        slideIndex: SLIDE_INDEX,
        shapeId: SHAPE_ID,
        text: { type: "string", description: "New text of the shape." },
      },
      required: ["slideIndex", "shapeId", "text"],
      additionalProperties: false,
    },
    kind: "write",
    requires: PPT_1_4,
    parse: (raw) => ({
      slideIndex: requireInteger(raw, "slideIndex", 1),
      shapeId: parseShapeId(raw),
      ...parseText(raw, "text"),
    }),
    preview: ({ slideIndex, shapeId, text }) =>
      run(async (context) => {
        const { shape, label, basis } = await loadShape(context, slideIndex, shapeId);
        const current = await shapeText(context, shape);
        if (current === undefined) throw new Error(`${label} cannot hold text.`);
        return {
          action: "Replace shape text",
          target: label,
          content: clip(text),
          ...(current.trim() === "" ? {} : { current: clip(current, 1000) }),
          basis,
        };
      }),
    execute: ({ slideIndex, shapeId, paragraphs }) =>
      run(async (context) => {
        const { shape, label } = await loadShape(context, slideIndex, shapeId);
        await writeShapeText(context, shape.textFrame.textRange, paragraphs, features);
        await context.sync();
        return { replaced: label };
      }),
  });

  const deleteShape = defineTool<{ slideIndex: number; shapeId: string }>({
    name: "delete_shape",
    description: `Deletes a shape from a slide. ${SLIDE_NUMBERS}`,
    parameters: {
      type: "object",
      properties: { slideIndex: SLIDE_INDEX, shapeId: SHAPE_ID },
      required: ["slideIndex", "shapeId"],
      additionalProperties: false,
    },
    kind: "write",
    requires: PPT_1_4,
    parse: (raw) => ({
      slideIndex: requireInteger(raw, "slideIndex", 1),
      shapeId: parseShapeId(raw),
    }),
    preview: ({ slideIndex, shapeId }) =>
      run(async (context) => {
        const { shape, label, basis } = await loadShape(context, slideIndex, shapeId);
        const text = await shapeText(context, shape);
        return {
          action: "Delete shape",
          target: label,
          content: "",
          current:
            text && text.trim() !== "" ? clip(text, 1000) : `(${String(shape.type)}, no text)`,
          basis,
        };
      }),
    execute: ({ slideIndex, shapeId }) =>
      run(async (context) => {
        const { shape, label } = await loadShape(context, slideIndex, shapeId);
        shape.delete();
        await context.sync();
        return { deleted: label };
      }),
  });

  const deleteSlides = defineTool<{ from: number; to: number }>({
    name: "delete_slides",
    description: `Deletes slides from..to. ${SLIDE_NUMBERS} The slides after them move up.`,
    parameters: {
      type: "object",
      properties: {
        from: { type: "integer", minimum: 1, description: "First slide number." },
        to: {
          type: "integer",
          minimum: 1,
          description: "Last slide number, included (default: same as from).",
        },
      },
      required: ["from"],
      additionalProperties: false,
    },
    kind: "write",
    requires: PPT_1_4,
    parse: (raw) => {
      const from = requireInteger(raw, "from", 1);
      const to = raw.to === undefined || raw.to === null ? from : requireInteger(raw, "to", 1);
      if (to < from) throw new ToolArgumentError('"to" must be greater than or equal to "from".');
      return { from, to };
    },
    preview: ({ from, to }) =>
      run(async (context) => {
        const slides = await loadSlides(context);
        pickSlide(slides, to);
        const lines = [];
        for (let index = from; index <= to; index += 1) {
          const summary = slideSummary(await slideTexts(context, slides[index - 1]));
          lines.push(`Slide ${index}: ${summary || "(no text)"}`);
        }
        return {
          action: "Delete slides",
          target: from === to ? `Slide ${from}` : `Slides ${from} to ${to}`,
          content: "",
          current: clip(lines.join("\n"), 1000),
          basis: `slides ${slideIds(slides.slice(from - 1, to))}`,
        };
      }),
    execute: ({ from, to }) =>
      run(async (context) => {
        const slides = await loadSlides(context);
        pickSlide(slides, to);
        const remaining = slides.length - (to - from + 1);
        for (const slide of slides.slice(from - 1, to)) slide.delete();
        await context.sync();
        return { deleted: plural(to - from + 1, "slide"), slideCount: remaining };
      }),
  });

  const addTextBox = defineTool<{
    slideIndex: number;
    text: string;
    paragraphs: SlideParagraph[];
    box: typeof DEFAULT_BOX;
  }>({
    name: "add_text_box",
    description: `Adds a text box to a slide, for text that has no placeholder (a note, a label, a callout). Position and size are in points from the top-left corner of the slide; read_slide shows where the other shapes are. ${SLIDE_NUMBERS} ${SLIDE_TEXT_HELP}`,
    parameters: {
      type: "object",
      properties: {
        slideIndex: SLIDE_INDEX,
        text: { type: "string", description: "Text of the new text box." },
        left: { type: "number", minimum: 0, description: `Default ${DEFAULT_BOX.left}.` },
        top: { type: "number", minimum: 0, description: `Default ${DEFAULT_BOX.top}.` },
        width: { type: "number", minimum: 1, description: `Default ${DEFAULT_BOX.width}.` },
        height: { type: "number", minimum: 1, description: `Default ${DEFAULT_BOX.height}.` },
      },
      required: ["slideIndex", "text"],
      additionalProperties: false,
    },
    kind: "write",
    requires: PPT_1_4,
    parse: (raw) => {
      const parsed = parseText(raw, "text");
      if (parsed.paragraphs.length === 0) throw new ToolArgumentError('"text" must not be empty.');
      return {
        slideIndex: requireInteger(raw, "slideIndex", 1),
        ...parsed,
        box: parseBoxGeometry(raw),
      };
    },
    preview: ({ slideIndex, text, box }) =>
      run(async (context) => {
        const slide = pickSlide(await loadSlides(context), slideIndex);
        return {
          action: "Add text box",
          target: `Slide ${slideIndex}, at left ${box.left}, top ${box.top} (${box.width} × ${box.height} pt)`,
          content: clip(text),
          basis: `slide ${slide.id}`,
        };
      }),
    execute: ({ slideIndex, paragraphs, box }) =>
      run(async (context) => {
        const slide = pickSlide(await loadSlides(context), slideIndex);
        const shape = slide.shapes.addTextBox("", box);
        try {
          await writeShapeText(context, shape.textFrame.textRange, paragraphs, features);
          shape.load("id");
          await context.sync();
        } catch (error) {
          // Leave no empty or half-filled box behind: a retry would add a second one.
          await undoPartial(context, () => shape.delete());
          throw error;
        }
        return { added: true, slideIndex, shapeId: shape.id };
      }),
  });

  const formatShapeText = defineTool<{ target: ShapeTextTarget; format: ShapeTextFormat }>({
    name: "format_shape_text",
    description: `Formats the text of a shape: all of it, or a text inside it (every occurrence, or one with occurrence). Sets bold, italic, underline, size in points, colour, font and paragraph alignment; only the formats given change. ${SLIDE_NUMBERS} Leave the template's formatting alone unless the user asks for a change.`,
    parameters: {
      type: "object",
      properties: {
        slideIndex: SLIDE_INDEX,
        shapeId: SHAPE_ID,
        find: {
          type: "string",
          description: "Text to format, within one paragraph (default: all the text).",
        },
        occurrence: {
          type: "integer",
          minimum: 1,
          description: "Only this occurrence of the text, counted from the start (default: all).",
        },
        ...SEARCH_OPTION_PROPERTIES,
        bold: { type: "boolean" },
        italic: { type: "boolean" },
        underline: { type: "boolean" },
        size: { type: "number", minimum: 1, maximum: 400, description: "Font size in points." },
        color: { type: "string", description: 'Font colour as "#RRGGBB".' },
        font: { type: "string", description: "Font name." },
        align: {
          type: "string",
          enum: Object.keys(ALIGNMENTS),
          description: "Alignment of the paragraphs that contain the text.",
        },
      },
      required: ["slideIndex", "shapeId"],
      additionalProperties: false,
    },
    kind: "write",
    requires: PPT_1_4,
    parse: (raw) => ({ target: parseShapeTextTarget(raw), format: parseShapeTextFormat(raw) }),
    preview: ({ target, format }) =>
      run(async (context) => {
        const { label, text, basis } = await resolveShapeText(context, target);
        return {
          action: "Format text",
          target: label,
          content: describeShapeFormat(format),
          ...(target.find === undefined && text.trim() !== "" ? { current: clip(text, 1000) } : {}),
          basis,
        };
      }),
    execute: ({ target, format }) =>
      run(async (context) => {
        const { ranges, label } = await resolveShapeText(context, target);
        for (const range of ranges) applyShapeFormat(range, format);
        await context.sync();
        return { formatted: label, format: describeShapeFormat(format) };
      }),
  });

  const listLayouts = defineTool<Record<string, never>>({
    name: "list_layouts",
    description:
      "Lists the slide layouts of the presentation's template: name, whether the layout has a title placeholder, its main text placeholder (body for bullets, subtitle, or none), and how many slides use it. Use the names with add_slides.",
    parameters: { type: "object", properties: {}, additionalProperties: false },
    kind: "read",
    requires: PPT_1_4,
    parse: () => ({}),
    execute: () =>
      run(async (context) => {
        const catalog = await loadLayouts(context, features);
        return {
          layouts: catalog.layouts.map((layout) => ({
            name: layout.name,
            ...(catalog.masterCount > 1 ? { master: layout.master } : {}),
            title: layout.title,
            body: layout.body,
            usedBy: layout.usedBy,
          })),
        };
      }),
  });

  const addSlides = defineTool<{ slides: NewSlide[]; afterSlide?: number }>({
    name: "add_slides",
    description: `Adds one or more slides (up to ${MAX_NEW_SLIDES}) ${
      features.moveSlides ? "after a given slide or " : ""
    }at the end of the presentation. Each slide uses a layout of the presentation's template, and its title and body go into the layout's placeholders, so the slides match the template. Call list_layouts first to see the layout names. Without a layout, the layout with a title and a body that the deck uses most is chosen (one with only a title when there is no body). ${SLIDE_TEXT_HELP}`,
    parameters: {
      type: "object",
      properties: {
        slides: {
          type: "array",
          minItems: 1,
          maxItems: MAX_NEW_SLIDES,
          items: {
            type: "object",
            properties: {
              layout: { type: "string", description: "Layout name, as list_layouts returns it." },
              title: { type: "string", description: "Slide title." },
              body: { type: "string", description: "Body text or bullets." },
            },
            additionalProperties: false,
          },
        },
        ...(features.moveSlides
          ? {
              afterSlide: {
                type: "integer",
                minimum: 0,
                description:
                  "Put the new slides after this slide number; 0 puts them first. Default: at the end.",
              },
            }
          : {}),
      },
      required: ["slides"],
      additionalProperties: false,
    },
    kind: "write",
    requires: PPT_1_4,
    parse: (raw) => {
      const slides = parseNewSlides(raw);
      const hasPosition =
        features.moveSlides && raw.afterSlide !== undefined && raw.afterSlide !== null;
      return {
        slides,
        ...(hasPosition ? { afterSlide: requireInteger(raw, "afterSlide", 0) } : {}),
      };
    },
    preview: ({ slides, afterSlide }) =>
      run(async (context) => {
        const catalog = await loadLayouts(context, features);
        const first = checkPosition(afterSlide, catalog.slideCount) + 1;
        const blocks = slides.map((slide, i) => {
          const layout = chooseLayout(catalog, slide);
          const heading = `Slide ${first + i}${layout ? ` (${layout.name})` : ""}`;
          return [heading, slide.title.trim(), slide.body.trim()].filter(Boolean).join("\n");
        });
        const count = plural(slides.length, "new slide");
        const anchor =
          afterSlide === undefined || afterSlide === 0
            ? undefined
            : pickSlide(await loadSlides(context), afterSlide);
        return {
          action: slides.length === 1 ? "Add slide" : "Add slides",
          target:
            afterSlide === undefined || afterSlide === catalog.slideCount
              ? `${count} at the end of the presentation`
              : afterSlide === 0
                ? `${count} at the beginning of the presentation`
                : `${count} after slide ${afterSlide}`,
          content: clip(blocks.join("\n\n")),
          ...(anchor ? { basis: `after slide ${anchor.id}` } : {}),
        };
      }),
    execute: ({ slides: specs, afterSlide }) =>
      run(async (context) => {
        const catalog = await loadLayouts(context, features);
        const position = checkPosition(afterSlide, catalog.slideCount);
        const layouts = specs.map((spec) => chooseLayout(catalog, spec));
        let created: PowerPoint.Slide[] | undefined;
        try {
          for (const layout of layouts) {
            context.presentation.slides.add(
              layout ? { layoutId: layout.id, slideMasterId: layout.masterId } : undefined
            );
          }
          await context.sync();
          created = (await loadSlides(context)).slice(catalog.slideCount);
          const described = await describeMany(
            context,
            created.map((slide) => slide.shapes),
            features,
            false
          );
          const results = [];
          for (const [i, spec] of specs.entries()) {
            const { shapes, infos } = described[i];
            const roles = classifyPlaceholders(infos);
            const slide = created[i];
            const result: Record<string, unknown> = {
              slideIndex: position + i + 1,
              ...(layouts[i] ? { layout: layouts[i]?.name } : {}),
            };
            if (spec.title.trim() !== "") {
              result.titleShapeId = await fillText(
                context,
                slide,
                shapes,
                roles.title,
                spec.title,
                TITLE_BOX
              );
            }
            if (spec.body.trim() !== "") {
              result.bodyShapeId = await fillText(
                context,
                slide,
                shapes,
                roles.body,
                spec.body,
                BODY_BOX
              );
            }
            results.push(result);
          }
          if (position < catalog.slideCount) {
            created.forEach((slide, i) => slide.moveTo(position + i));
          }
          await context.sync();
          return { added: plural(specs.length, "slide"), slides: results };
        } catch (error) {
          await removeAddedSlides(context, created, catalog.slideCount);
          throw error;
        }
      }),
  });

  /** Writes text into a placeholder, or into a new text box when the layout has none. */
  async function fillText(
    context: PowerPoint.RequestContext,
    slide: PowerPoint.Slide,
    shapes: PowerPoint.Shape[],
    placeholder: number | undefined,
    text: string,
    box: TextBoxStyle
  ): Promise<string> {
    const paragraphs = parseSlideText(text);
    let shape = placeholder === undefined ? undefined : shapes[placeholder];
    if (!shape) {
      shape = slide.shapes.addTextBox("", box.geometry);
      shape.load("id");
    }
    await writeShapeText(context, shape.textFrame.textRange, paragraphs, features);
    if (placeholder === undefined) {
      const font = shape.textFrame.textRange.font;
      font.size = box.size;
      if (box.bold) font.bold = true;
    }
    await context.sync();
    return shape.id;
  }

  return [
    getSelectedSlideText,
    listSlides,
    readSlide,
    listLayouts,
    addSlides,
    addTextBox,
    setShapeText,
    formatShapeText,
    deleteShape,
    deleteSlides,
  ];
}

export function createPowerPointToolset(
  run: PowerPointRun,
  isSupported: RequirementCheck = () => false
): HostToolset {
  const tools = createPowerPointTools(run, powerPointFeatures(isSupported));
  const getSelectedSlideText = tools[0];
  return {
    hostName: "PowerPoint",
    tools,
    readSelection: async () => {
      const { slides } = (await getSelectedSlideText.execute({})) as {
        slides: Array<{ slideIndex: number; shapes: Array<{ text: string }> }>;
      };
      if (slides.length === 0) return "";
      return slides
        .map(
          (slide) =>
            `Slide ${slide.slideIndex} text:\n${slide.shapes.map((shape) => shape.text).join("\n")}`
        )
        .join("\n\n");
    },
  };
}
