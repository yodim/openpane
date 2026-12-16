/* global PowerPoint */

import {
  AnyToolSpec,
  HostToolset,
  Requirement,
  RequirementCheck,
  ToolArgumentError,
  clip,
  defineTool,
  requireInteger,
  requireString,
} from "./common";
import { SlideParagraph, layoutSlideText, parseSlideText } from "./slideText";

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
  return { placeholderTypes: check("1.8"), indentLevels: check("1.10") };
}

const TEXT_SHAPE_TYPES = new Set(["GeometricShape", "TextBox", "Placeholder", "Callout"]);
const TITLE_TYPES = new Set(["Title", "CenterTitle", "VerticalTitle"]);
const BODY_TYPES = new Set(["Body", "Content", "VerticalBody", "VerticalContent"]);
const SNIPPET_CHARS = 120;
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

/** Loads the shapes of a slide or layout with their geometry, and optionally their text. */
async function describeShapes(
  context: PowerPoint.RequestContext,
  collection: PowerPoint.ShapeCollection,
  features: PowerPointFeatures,
  withText = true
): Promise<{ shapes: PowerPoint.Shape[]; infos: ShapeInfo[] }> {
  collection.load("items/id,items/name,items/type,items/left,items/top,items/width,items/height");
  await context.sync();
  const shapes = collection.items;
  const texts = withText ? await loadTexts(context, shapes) : [];
  const placeholders = await loadPlaceholderTypes(context, shapes, features);
  const infos = shapes.map((shape, index) => ({
    id: shape.id,
    name: shape.name,
    type: String(shape.type),
    ...(placeholders[index] !== undefined ? { placeholder: placeholders[index] } : {}),
    left: Math.round(shape.left),
    top: Math.round(shape.top),
    width: Math.round(shape.width),
    height: Math.round(shape.height),
    ...(texts[index] !== undefined ? { text: texts[index] } : {}),
  }));
  return { shapes, infos };
}

/**
 * Finds the title and body placeholders among shapes. With placeholder types this is exact; without
 * them, the title is the highest placeholder and the body the largest other one, ignoring the thin
 * footer, date and slide number strips at the bottom.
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
  return { title, body };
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
): Promise<{ shape: PowerPoint.Shape; label: string }> {
  const slide = pickSlide(await loadSlides(context), slideIndex);
  const shape = slide.shapes.getItemOrNullObject(shapeId);
  shape.load("id,name,type");
  await context.sync();
  if (shape.isNullObject) {
    throw new Error(
      `Slide ${slideIndex} has no shape with id "${shapeId}". Call read_slide to get the shape ids.`
    );
  }
  return { shape, label: `Slide ${slideIndex}, shape "${shape.name}"` };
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

const SLIDE_INDEX = { type: "integer", minimum: 1, description: "Slide number, from 1." };
const SHAPE_ID = { type: "string", description: "Shape id, as read_slide returns it." };

export function createPowerPointTools(
  run: PowerPointRun,
  features: PowerPointFeatures = { placeholderTypes: false, indentLevels: false }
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
        const { shape, label } = await loadShape(context, slideIndex, shapeId);
        const current = await shapeText(context, shape);
        if (current === undefined) throw new Error(`${label} cannot hold text.`);
        return {
          action: "Replace shape text",
          target: label,
          content: clip(text),
          ...(current.trim() === "" ? {} : { current: clip(current, 1000) }),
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
        const { shape, label } = await loadShape(context, slideIndex, shapeId);
        const text = await shapeText(context, shape);
        return {
          action: "Delete shape",
          target: label,
          content: "",
          current:
            text && text.trim() !== "" ? clip(text, 1000) : `(${String(shape.type)}, no text)`,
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

  const addTextBox = defineTool<{ slideIndex: number; text: string; paragraphs: SlideParagraph[] }>(
    {
      name: "add_text_box",
      description: `Adds a text box to a slide. ${SLIDE_NUMBERS} ${SLIDE_TEXT_HELP}`,
      parameters: {
        type: "object",
        properties: {
          slideIndex: SLIDE_INDEX,
          text: { type: "string", description: "Text of the new text box." },
        },
        required: ["slideIndex", "text"],
        additionalProperties: false,
      },
      kind: "write",
      requires: PPT_1_4,
      parse: (raw) => {
        const parsed = parseText(raw, "text");
        if (parsed.paragraphs.length === 0)
          throw new ToolArgumentError('"text" must not be empty.');
        return { slideIndex: requireInteger(raw, "slideIndex", 1), ...parsed };
      },
      preview: ({ slideIndex, text }) => ({
        action: "Add text box",
        target: `Slide ${slideIndex}`,
        content: clip(text),
      }),
      execute: ({ slideIndex, paragraphs }) =>
        run(async (context) => {
          const slide = pickSlide(await loadSlides(context), slideIndex);
          const box = slide.shapes.addTextBox("", { left: 60, top: 120, width: 600, height: 200 });
          await writeShapeText(context, box.textFrame.textRange, paragraphs, features);
          box.load("id");
          await context.sync();
          return { added: true, slideIndex, shapeId: box.id };
        }),
    }
  );

  const addSlideWithText = defineTool<{ title: string; body: string }>({
    name: "add_slide_with_text",
    description: "Adds a new slide at the end of the presentation with a title and a body text.",
    parameters: {
      type: "object",
      properties: {
        title: { type: "string", description: "Slide title." },
        body: { type: "string", description: "Body text. Use new lines for separate points." },
      },
      required: ["title", "body"],
      additionalProperties: false,
    },
    kind: "write",
    requires: PPT_1_4,
    parse: (raw) => ({
      title: requireString(raw, "title"),
      body: requireString(raw, "body", { allowEmpty: true }),
    }),
    preview: ({ title, body }) => ({
      action: "Add slide",
      target: "New slide at the end of the presentation",
      content: clip(`${title}\n\n${body}`),
    }),
    execute: ({ title, body }) =>
      run(async (context) => {
        context.presentation.slides.add();
        await context.sync();
        const slides = await loadSlides(context);
        const slide = slides[slides.length - 1];
        const titleBox = slide.shapes.addTextBox(title, {
          left: 40,
          top: 30,
          width: 880,
          height: 70,
        });
        titleBox.textFrame.textRange.font.size = 32;
        titleBox.textFrame.textRange.font.bold = true;
        if (body.trim() !== "") {
          const bodyBox = slide.shapes.addTextBox(body, {
            left: 40,
            top: 120,
            width: 880,
            height: 380,
          });
          bodyBox.textFrame.textRange.font.size = 20;
        }
        await context.sync();
        return { added: true, slideIndex: slides.length };
      }),
  });

  return [
    getSelectedSlideText,
    listSlides,
    readSlide,
    addTextBox,
    addSlideWithText,
    setShapeText,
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
