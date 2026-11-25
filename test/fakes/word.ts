/** Thin fake of the Word objects used by src/tools/word.ts. */
export function createFakeWord(initial: { paragraphs: string[]; selection: string }) {
  const state = { paragraphs: [...initial.paragraphs], selection: initial.selection };
  const operations: string[] = [];

  const selectionRange = () => ({
    get text() {
      return state.selection;
    },
    load() {
      return this;
    },
    insertText(text: string, location: string) {
      operations.push(`insertText:${location}:${text}`);
      if (location === "Replace") {
        const at = state.paragraphs.findIndex((p) => p.includes(state.selection) && state.selection !== "");
        if (at !== -1) state.paragraphs[at] = state.paragraphs[at].replace(state.selection, text);
        state.selection = text;
      }
      return { text, load() {} };
    },
    insertParagraph(text: string, location: string) {
      operations.push(`selection.insertParagraph:${location}:${text}`);
      const at = state.paragraphs.findIndex((p) => p.includes(state.selection));
      state.paragraphs.splice(at === -1 ? state.paragraphs.length : at + 1, 0, text);
    },
  });

  const context = {
    document: {
      body: {
        get text() {
          return state.paragraphs.join("\r");
        },
        load() {
          return this;
        },
        insertParagraph(text: string, location: string) {
          operations.push(`body.insertParagraph:${location}:${text}`);
          if (location === "Start") state.paragraphs.unshift(text);
          else state.paragraphs.push(text);
        },
      },
      getSelection: selectionRange,
    },
    async sync() {},
  };

  return {
    state,
    operations,
    run: <T>(batch: (ctx: Word.RequestContext) => Promise<T>) => batch(context as unknown as Word.RequestContext),
  };
}
