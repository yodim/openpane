import { execFileSync } from "node:child_process";
import { mkdtempSync, readFileSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterAll, describe, expect, it } from "vitest";

const script = join(__dirname, "..", "manifests", "generate.js");
const dir = mkdtempSync(join(tmpdir(), "manifest-test-"));

function generate(...args: string[]): string {
  const out = join(dir, `${args[0]}.xml`);
  execFileSync(process.execPath, [script, ...args, "--out", out], { stdio: "pipe" });
  return readFileSync(out, "utf8");
}

afterAll(() => rmSync(dir, { recursive: true, force: true }));

describe("manifest generation", () => {
  it("fills the template for the dev target with all three hosts", () => {
    const xml = generate("dev", "https://localhost:3000");
    expect(xml).not.toMatch(/\{\{/);
    expect(xml).toContain('<SourceLocation DefaultValue="https://localhost:3000/taskpane.html"/>');
    for (const host of ["Document", "Workbook", "Presentation"]) {
      expect(xml).toContain(`<Host Name="${host}"/>`);
      expect(xml).toContain(`<Host xsi:type="${host}">`);
    }
  });

  it("derives a stable, distinct id per target and accepts other base URLs", () => {
    const dev = generate("dev", "https://localhost:3000");
    const again = generate("dev", "https://localhost:3000/");
    const other = generate("internal", "https://addin.example.test/office");
    const id = (xml: string) => /<Id>([^<]+)<\/Id>/.exec(xml)![1];
    expect(id(dev)).toBe(id(again));
    expect(id(dev)).not.toBe(id(other));
    expect(other).toContain("https://addin.example.test/office/taskpane.html");
  });

  it("refuses a non-https base URL", () => {
    expect(() => generate("dev", "http://localhost:3000")).toThrow();
  });
});
