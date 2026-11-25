/* global PowerPoint */

import {
  AnyToolSpec,
  HostToolset,
  ToolArgumentError,
  clip,
  defineTool,
  requireInteger,
  requireString,
} from "./common";

export type PowerPointRun = <T>(
  batch: (context: PowerPoint.RequestContext) => Promise<T>
) => Promise<T>;

const TEXT_SHAPE_TYPES = new Set(["GeometricShape", "TextBox", "Placeholder", "Callout"]);
const SNIPPET_CHARS = 120;

interface ShapeText {
  name: string;
  text: string;
}

/** Reads the text of every text-capable shape on a slide; shapes that cannot hold text are skipped. */
async function readSlideTexts(
  context: PowerPoint.RequestContext,
  slide: PowerPoint.Slide
): Promise<ShapeText[]> {
  const shapes = slide.shapes;
  shapes.load("items/id,items/name,items/type");
  await context.sync();
  const candidates = shapes.items.filter((shape) => TEXT_SHAPE_TYPES.has(String(shape.type)));
  const collect = (ranges: Array<{ name: string; range: PowerPoint.TextRange }>): ShapeText[] =>
    ranges
      .filter(({ range }) => range.text.trim() !== "")
      .map(({ name, range }) => ({ name, text: range.text }));

  // Fast path: load every text range in one round trip.
  try {
    const ranges = candidates.map((shape) => ({
      name: shape.name,
      range: shape.textFrame.textRange,
    }));
    ranges.forEach(({ range }) => range.load("text"));
    await context.sync();
    return collect(ranges);
  } catch {
    // One shape without a text frame fails the whole batch; read them one by one instead.
  }
  const result: ShapeText[] = [];
  for (const shape of candidates) {
    try {
      const range = shape.textFrame.textRange;
      range.load("text");
      // eslint-disable-next-line office-addins/no-context-sync-in-loop
      await context.sync();
      result.push(...collect([{ name: shape.name, range }]));
    } catch {
      // this shape has no text frame on this platform; skip it
    }
  }
  return result;
}

async function slideIds(context: PowerPoint.RequestContext): Promise<string[]> {
  const slides = context.presentation.slides;
  slides.load("items/id");
  await context.sync();
  return slides.items.map((slide) => slide.id);
}

export function createPowerPointTools(run: PowerPointRun): AnyToolSpec[] {
  const getSelectedSlideText = defineTool<Record<string, never>>({
    name: "get_selected_slide_text",
    description:
      "Returns the 1-based index and the text of each shape of the currently selected slide(s).",
    parameters: { type: "object", properties: {}, additionalProperties: false },
    kind: "read",
    parse: () => ({}),
    execute: () =>
      run(async (context) => {
        const ids = await slideIds(context);
        const selected = context.presentation.getSelectedSlides();
        selected.load("items/id");
        await context.sync();
        const slides = [];
        for (const slide of selected.items) {
          slides.push({
            slideIndex: ids.indexOf(slide.id) + 1,
            shapes: await readSlideTexts(context, slide),
          });
        }
        return { slides };
      }),
  });

  const listSlides = defineTool<Record<string, never>>({
    name: "list_slides",
    description:
      "Lists the slides of the presentation with their 1-based index and the beginning of their text.",
    parameters: { type: "object", properties: {}, additionalProperties: false },
    kind: "read",
    parse: () => ({}),
    execute: () =>
      run(async (context) => {
        const slides = context.presentation.slides;
        slides.load("items/id");
        await context.sync();
        const list = [];
        for (const [i, slide] of slides.items.entries()) {
          const texts = await readSlideTexts(context, slide);
          const joined = texts.map((t) => t.text.replace(/\s+/g, " ").trim()).join(" | ");
          list.push({
            slideIndex: i + 1,
            text: joined.length > SNIPPET_CHARS ? `${joined.slice(0, SNIPPET_CHARS)}…` : joined,
          });
        }
        return { count: list.length, slides: list };
      }),
  });

  const addTextBox = defineTool<{ slideIndex: number; text: string }>({
    name: "add_text_box",
    description: "Adds a text box with the given text to the slide at slideIndex (1-based).",
    parameters: {
      type: "object",
      properties: {
        slideIndex: { type: "integer", minimum: 1, description: "1-based slide index." },
        text: { type: "string", description: "Text of the new text box." },
      },
      required: ["slideIndex", "text"],
      additionalProperties: false,
    },
    kind: "write",
    parse: (raw) => ({
      slideIndex: requireInteger(raw, "slideIndex", 1),
      text: requireString(raw, "text"),
    }),
    preview: ({ slideIndex, text }) => ({
      action: "Add text box",
      target: `Slide ${slideIndex}`,
      content: clip(text),
    }),
    execute: ({ slideIndex, text }) =>
      run(async (context) => {
        const slides = context.presentation.slides;
        slides.load("items/id");
        await context.sync();
        if (slideIndex > slides.items.length) {
          throw new ToolArgumentError(
            `There is no slide ${slideIndex}; the presentation has ${slides.items.length}.`
          );
        }
        slides.items[slideIndex - 1].shapes.addTextBox(text, {
          left: 60,
          top: 120,
          width: 600,
          height: 200,
        });
        await context.sync();
        return { added: true, slideIndex };
      }),
  });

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
        const slides = context.presentation.slides;
        slides.load("items/id");
        await context.sync();
        const slide = slides.items[slides.items.length - 1];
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
        return { added: true, slideIndex: slides.items.length };
      }),
  });

  return [getSelectedSlideText, listSlides, addTextBox, addSlideWithText];
}

export function createPowerPointToolset(run: PowerPointRun): HostToolset {
  const tools = createPowerPointTools(run);
  const getSelectedSlideText = tools[0];
  return {
    hostName: "PowerPoint",
    tools,
    readSelection: async () => {
      const { slides } = (await getSelectedSlideText.execute({})) as {
        slides: Array<{ slideIndex: number; shapes: ShapeText[] }>;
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
