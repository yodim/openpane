/**
 * Fake of the PowerPoint objects used by src/tools/powerpoint.ts: slide masters with layouts,
 * slides made from a layout's placeholders, shapes with geometry, and text frames that record the
 * paragraph and font formatting set through text ranges. load() is a no-op and properties are live.
 */

/**
 * Operations that fail, as PowerPoint fails on a value it refuses: to test half-done writes. One set
 * for the module, emptied by each createFakePowerPoint.
 */
const failing = new Set<string>();

function check(operation: string): void {
  if (failing.has(operation)) throw new Error(`InvalidArgument: ${operation} refused.`);
}

interface Geometry {
  left: number;
  top: number;
  width: number;
  height: number;
}

interface PlaceholderSpec extends Geometry {
  name: string;
  placeholder: string;
  bullets?: boolean;
}

export class FakeTextFrame {
  text = "";
  paragraphs: Array<{ bullet: boolean; level: number; align?: string }> = [];
  /** Font properties set through text ranges, in order. */
  formats: Array<{ text: string; property: string; value: unknown }> = [];

  constructor(
    text: string,
    readonly defaultBullet: boolean,
    /** Level PowerPoint reports for top-level paragraphs (the API does not document it). */
    readonly baseLevel = 0
  ) {
    this.setText(text);
  }

  setText(text: string): void {
    this.text = text;
    this.paragraphs = text
      .split("\n")
      .map(() => ({ bullet: this.defaultBullet, level: this.baseLevel }));
    this.formats = [];
  }

  get textRange(): FakeTextRange {
    return new FakeTextRange(this, 0, undefined);
  }

  /** Indexes of the paragraphs that a span touches. */
  paragraphsIn(start: number, end: number): number[] {
    const indexes: number[] = [];
    let offset = 0;
    this.text.split("\n").forEach((paragraph, index) => {
      const paragraphEnd = offset + paragraph.length;
      if (start <= paragraphEnd && end >= offset && !(end === offset && start < offset))
        indexes.push(index);
      offset = paragraphEnd + 1;
    });
    return indexes;
  }

  /** Texts that received a font property, such as every bold span. */
  formatted(property: string, value: unknown = true): string[] {
    return this.formats
      .filter((f) => f.property === property && f.value === value)
      .map((f) => f.text);
  }

  /** One line per paragraph: bullet mark, level and text. */
  describe(): string[] {
    return this.text
      .split("\n")
      .map(
        (text, i) => `${this.paragraphs[i].bullet ? "•" : "-"}${this.paragraphs[i].level} ${text}`
      );
  }
}

export class FakeTextRange {
  constructor(
    readonly frame: FakeTextFrame,
    readonly start: number,
    readonly length: number | undefined
  ) {}

  private get end(): number {
    return this.length === undefined ? this.frame.text.length : this.start + this.length;
  }

  load() {
    return this;
  }

  get text(): string {
    return this.frame.text.slice(this.start, this.end);
  }

  set text(value: string) {
    check("text");
    if (this.start !== 0 || this.length !== undefined) {
      throw new Error("Not supported by the fake: setting the text of a substring.");
    }
    this.frame.setText(value);
  }

  getSubstring(start: number, length?: number): FakeTextRange {
    if (this.start + start > this.frame.text.length)
      throw new Error("InvalidArgument: start is out of range.");
    return new FakeTextRange(this.frame, this.start + start, length);
  }

  get font() {
    // eslint-disable-next-line @typescript-eslint/no-this-alias
    const range = this;
    const record = (property: string) => ({
      set(value: unknown) {
        range.frame.formats.push({ text: range.text, property, value });
      },
      enumerable: true,
    });
    const font = {};
    for (const property of ["bold", "italic", "underline", "size", "color", "name"]) {
      Object.defineProperty(font, property, record(property));
    }
    return font as Record<string, unknown>;
  }

  get paragraphFormat() {
    const frame = this.frame;
    const indexes = frame.paragraphsIn(this.start, this.end);
    return {
      load() {
        return this;
      },
      bulletFormat: {
        set visible(value: boolean) {
          for (const i of indexes) frame.paragraphs[i].bullet = value;
        },
      },
      get indentLevel(): number {
        return frame.paragraphs[indexes[0]].level;
      },
      set indentLevel(value: number) {
        for (const i of indexes) frame.paragraphs[i].level = value;
      },
      set horizontalAlignment(value: string) {
        for (const i of indexes) frame.paragraphs[i].align = value;
      },
    };
  }
}

let nextShapeId = 100;

export class FakeShape implements Geometry {
  isNullObject = false;
  left: number;
  top: number;
  width: number;
  height: number;
  frame: FakeTextFrame | undefined;
  owner: FakeShape[] | undefined;

  constructor(
    readonly id: string,
    public name: string,
    readonly type: string,
    geometry: Geometry,
    options: { text?: string; placeholder?: string; bullets?: boolean; baseLevel?: number } = {}
  ) {
    ({ left: this.left, top: this.top, width: this.width, height: this.height } = geometry);
    this.placeholder = options.placeholder;
    if (options.text !== undefined) {
      this.frame = new FakeTextFrame(options.text, options.bullets ?? false, options.baseLevel);
    }
  }

  readonly placeholder: string | undefined;

  load() {
    return this;
  }

  get textFrame(): FakeTextFrame {
    if (!this.frame) throw new Error("InvalidArgument: this shape has no text frame.");
    return this.frame;
  }

  get placeholderFormat() {
    if (this.type !== "Placeholder")
      throw new Error("InvalidArgument: the shape is not a placeholder.");
    const type = this.placeholder;
    return {
      type,
      load() {
        return this;
      },
    };
  }

  delete(): void {
    if (!this.owner) throw new Error("Not supported by the fake: deleting a layout shape.");
    this.owner.splice(this.owner.indexOf(this), 1);
  }
}

function shapeCollection(items: FakeShape[], baseLevel: number) {
  return {
    get items() {
      return items;
    },
    load() {
      return this;
    },
    addTextBox(text: string, geometry: Geometry) {
      const shape = new FakeShape(
        String(nextShapeId++),
        `TextBox ${items.length + 1}`,
        "TextBox",
        geometry,
        {
          text,
          baseLevel,
        }
      );
      shape.owner = items;
      items.push(shape);
      return shape;
    },
    getItemOrNullObject(id: string) {
      return items.find((shape) => shape.id === id) ?? { isNullObject: true, load() {} };
    },
  };
}

export class FakeLayout {
  constructor(
    readonly id: string,
    readonly name: string,
    readonly specs: PlaceholderSpec[]
  ) {}

  load() {
    return this;
  }

  get shapes() {
    const shapes = this.specs.map(
      (spec, i) =>
        new FakeShape(`${this.id}-${i}`, spec.name, "Placeholder", spec, {
          text: "",
          placeholder: spec.placeholder,
        })
    );
    return shapeCollection(shapes, 0);
  }
}

export class FakeMaster {
  constructor(
    readonly id: string,
    readonly name: string,
    readonly layoutItems: FakeLayout[]
  ) {}

  get layouts() {
    const items = this.layoutItems;
    return {
      items,
      load() {
        return this;
      },
    };
  }
}

export class FakeSlide {
  shapeItems: FakeShape[] = [];
  deleted = false;

  constructor(
    readonly id: string,
    readonly layout: FakeLayout,
    readonly slideMaster: FakeMaster,
    private readonly baseLevel: number,
    private readonly list: FakeSlide[]
  ) {}

  get shapes() {
    return shapeCollection(this.shapeItems, this.baseLevel);
  }

  add(shape: FakeShape): FakeShape {
    shape.owner = this.shapeItems;
    this.shapeItems.push(shape);
    return shape;
  }

  delete(): void {
    this.list.splice(this.list.indexOf(this), 1);
  }

  moveTo(index: number): void {
    check("slide.moveTo");
    this.list.splice(this.list.indexOf(this), 1);
    this.list.splice(index, 0, this);
  }
}

const TITLE = { left: 60, top: 30, width: 840, height: 80 };

export function createFakePowerPoint(options: { baseLevel?: number } = {}) {
  failing.clear();
  const baseLevel = options.baseLevel ?? 0;
  const titleSlide = new FakeLayout("L1", "Title Slide", [
    { name: "Title 1", placeholder: "CenterTitle", left: 120, top: 140, width: 720, height: 120 },
    { name: "Subtitle 2", placeholder: "Subtitle", left: 120, top: 280, width: 720, height: 80 },
  ]);
  const titleAndContent = new FakeLayout("L2", "Title and Content", [
    { name: "Title 1", placeholder: "Title", ...TITLE },
    {
      name: "Content Placeholder 2",
      placeholder: "Body",
      left: 60,
      top: 130,
      width: 840,
      height: 340,
      bullets: true,
    },
    { name: "Date Placeholder 3", placeholder: "Date", left: 60, top: 500, width: 200, height: 30 },
    {
      name: "Footer Placeholder 4",
      placeholder: "Footer",
      left: 320,
      top: 500,
      width: 320,
      height: 30,
    },
    {
      name: "Slide Number Placeholder 5",
      placeholder: "SlideNumber",
      left: 700,
      top: 500,
      width: 200,
      height: 30,
    },
  ]);
  const titleOnly = new FakeLayout("L3", "Title Only", [
    { name: "Title 1", placeholder: "Title", ...TITLE },
  ]);
  const blank = new FakeLayout("L4", "Blank", []);
  const master = new FakeMaster("M1", "Office Theme", [
    titleSlide,
    titleAndContent,
    titleOnly,
    blank,
  ]);
  const masters = [master];

  const slides: FakeSlide[] = [];
  let nextSlideId = 1;
  const newSlide = (layout: FakeLayout, slideMaster: FakeMaster) => {
    const slide = new FakeSlide(`s${nextSlideId++}`, layout, slideMaster, baseLevel, slides);
    for (const spec of layout.specs) {
      slide.add(
        new FakeShape(String(nextShapeId++), spec.name, "Placeholder", spec, {
          text: "",
          placeholder: spec.placeholder,
          bullets: spec.bullets,
          baseLevel,
        })
      );
    }
    slides.push(slide);
    return slide;
  };

  const first = newSlide(titleSlide, master);
  first.shapeItems[0].textFrame.setText("Quarterly review");
  first.shapeItems.splice(1, 1); // the subtitle was deleted
  first.add(
    new FakeShape("pic", "Picture 2", "Image", { left: 600, top: 300, width: 200, height: 150 })
  );
  const second = newSlide(titleAndContent, master);
  second.shapeItems.splice(2); // no footers on this slide
  second.shapeItems[0].textFrame.setText("Agenda");
  second.shapeItems[1].name = "Content 2";
  second.shapeItems[1].textFrame.setText("Revenue\nCosts");

  let selected = [second];
  const context = {
    presentation: {
      slides: {
        // A snapshot, like Office.js collections after load.
        get items() {
          return slides.slice();
        },
        load() {
          return this;
        },
        add(addOptions: { layoutId?: string; slideMasterId?: string } = {}) {
          const slideMaster =
            masters.find((m) => m.id === addOptions.slideMasterId) ??
            slides[slides.length - 1]?.slideMaster ??
            masters[0];
          const layout = addOptions.layoutId
            ? slideMaster.layoutItems.find((l) => l.id === addOptions.layoutId)
            : slideMaster.layoutItems[0];
          if (!layout) throw new Error("InvalidArgument: the layout is not in the slide master.");
          newSlide(layout, slideMaster);
        },
      },
      slideMasters: {
        items: masters,
        load() {
          return this;
        },
      },
      getSelectedSlides() {
        return { items: selected, load() {} };
      },
    },
    async sync() {},
  };
  return {
    slides,
    masters,
    failing,
    select(indexes: number[]) {
      selected = indexes.map((i) => slides[i]);
    },
    /** The text frame of a shape, by slide index (from 0) and shape name. */
    frame(slide: number, name: string): FakeTextFrame {
      const shape = slides[slide].shapeItems.find((s) => s.name === name);
      if (!shape) throw new Error(`no shape ${name} on slide ${slide}`);
      return shape.textFrame;
    },
    run: <T>(batch: (ctx: PowerPoint.RequestContext) => Promise<T>) =>
      batch(context as unknown as PowerPoint.RequestContext),
  };
}

export type FakePowerPoint = ReturnType<typeof createFakePowerPoint>;
