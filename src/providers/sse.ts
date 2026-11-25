/**
 * Incremental parser for text/event-stream bodies. Feed it decoded chunks in any split; it
 * returns the `data` payload of every event completed by that chunk.
 */
export class SseParser {
  private buffer = "";
  private dataLines: string[] = [];

  push(chunk: string): string[] {
    this.buffer += chunk;
    const events: string[] = [];
    let newline = this.buffer.indexOf("\n");
    while (newline !== -1) {
      let line = this.buffer.slice(0, newline);
      this.buffer = this.buffer.slice(newline + 1);
      if (line.endsWith("\r")) line = line.slice(0, -1);
      this.processLine(line, events);
      newline = this.buffer.indexOf("\n");
    }
    return events;
  }

  /** Call at end of stream: dispatches a final event that was not followed by a blank line. */
  flush(): string[] {
    const events: string[] = [];
    if (this.buffer.length > 0) {
      const line = this.buffer.endsWith("\r") ? this.buffer.slice(0, -1) : this.buffer;
      this.buffer = "";
      this.processLine(line, events);
    }
    this.dispatch(events);
    return events;
  }

  private processLine(line: string, events: string[]): void {
    if (line === "") {
      this.dispatch(events);
      return;
    }
    if (line.startsWith(":")) return; // comment / keep-alive
    const colon = line.indexOf(":");
    const field = colon === -1 ? line : line.slice(0, colon);
    let value = colon === -1 ? "" : line.slice(colon + 1);
    if (value.startsWith(" ")) value = value.slice(1);
    if (field === "data") this.dataLines.push(value);
  }

  private dispatch(events: string[]): void {
    if (this.dataLines.length === 0) return;
    events.push(this.dataLines.join("\n"));
    this.dataLines = [];
  }
}
