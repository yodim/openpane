/** Thin fake of the PowerPoint objects used by src/tools/powerpoint.ts. */

interface FakeShape {
  name: string;
  type: string;
  textFrame: { textRange: { text: string; load: () => void; font: { size?: number; bold?: boolean } } };
  options?: unknown;
}

function textShape(name: string, text: string, type = "TextBox", options?: unknown): FakeShape {
  return { name, type, options, textFrame: { textRange: { text, load: () => undefined, font: {} } } };
}

function imageShape(name: string): FakeShape {
  return {
    name,
    type: "Image",
    get textFrame(): FakeShape["textFrame"] {
      throw new Error("InvalidArgument: no text frame");
    },
  };
}

class FakeSlide {
  shapeItems: FakeShape[];
  constructor(
    public id: string,
    shapes: FakeShape[]
  ) {
    this.shapeItems = shapes;
  }
  get shapes() {
    const slide = this;
    return {
      get items() {
        return slide.shapeItems;
      },
      load() {
        return this;
      },
      addTextBox(text: string, options: unknown) {
        const shape = textShape(`TextBox ${slide.shapeItems.length + 1}`, text, "TextBox", options);
        slide.shapeItems.push(shape);
        return shape;
      },
    };
  }
}

export function createFakePowerPoint() {
  const slides = [
    new FakeSlide("s1", [textShape("Title 1", "Quarterly review", "Placeholder"), imageShape("Picture 2")]),
    new FakeSlide("s2", [textShape("Title 1", "Agenda", "Placeholder"), textShape("Content 2", "Revenue\nCosts")]),
  ];
  let selected = [slides[1]];
  let nextId = 3;
  const context = {
    presentation: {
      slides: {
        get items() {
          return slides;
        },
        load() {
          return this;
        },
        add() {
          slides.push(new FakeSlide(`s${nextId++}`, []));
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
    select(indexes: number[]) {
      selected = indexes.map((i) => slides[i]);
    },
    run: <T>(batch: (ctx: PowerPoint.RequestContext) => Promise<T>) =>
      batch(context as unknown as PowerPoint.RequestContext),
  };
}
