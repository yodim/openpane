import { execFileSync } from "node:child_process";
import { mkdtempSync, readFileSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterAll, describe, expect, it } from "vitest";

const script = join(__dirname, "..", "installers", "windows", "generate.js");
const dir = mkdtempSync(join(tmpdir(), "installer-test-"));
const url = "https://example.github.io/openpane/manifest.xml";

function generate(...args: string[]): void {
  execFileSync(process.execPath, [script, ...args, "--out", dir], { stdio: "pipe" });
}

function read(name: string): string {
  return readFileSync(join(dir, name), "utf8");
}

afterAll(() => rmSync(dir, { recursive: true, force: true }));

describe("Windows installer generation", () => {
  it("writes both scripts with the manifest URL and Windows line endings", () => {
    generate(url);
    const install = read("Install-OpenPane.cmd");
    const uninstall = read("Uninstall-OpenPane.cmd");
    expect(install).toContain(`set "MANIFEST_URL=${url}"`);
    for (const text of [install, uninstall]) {
      expect(text).not.toMatch(/\{\{/);
      expect(text).not.toMatch(/[^\r]\n/);
      expect(text.startsWith("@echo off\r\n")).toBe(true);
    }
  });

  it("registers for the current user only, under the Office developer add-ins key", () => {
    generate(url);
    const install = read("Install-OpenPane.cmd");
    expect(install).toContain("HKCU:\\Software\\Microsoft\\Office\\16.0\\WEF\\Developer");
    expect(install).not.toMatch(/HKLM/i);
    expect(install).toContain("%LOCALAPPDATA%\\OpenPane\\manifest.xml");
  });

  it("uninstalls only the id read from its own manifest", () => {
    generate(url);
    const uninstall = read("Uninstall-OpenPane.cmd");
    expect(uninstall).toContain("([xml](Get-Content -Raw $env:MANIFEST)).OfficeApp.Id");
    expect(uninstall).toContain("Remove-ItemProperty -Path $key -Name $id");
    expect(uninstall).not.toMatch(/Remove-Item -Path \$key|reg(\.exe)? delete/i);
  });

  it("refuses URLs that are not https or that are unsafe in a .cmd file", () => {
    for (const bad of [
      "http://example.github.io/manifest.xml",
      "not a url",
      "https://example.github.io/a%20b/manifest.xml",
      "https://example.github.io/manifest.xml?a=1&b=2",
    ]) {
      expect(() => generate(bad)).toThrow();
    }
  });
});
