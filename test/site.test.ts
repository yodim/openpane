import { execFileSync } from "node:child_process";
import { existsSync, mkdtempSync, readFileSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterAll, describe, expect, it } from "vitest";

const script = join(__dirname, "..", "site", "generate.js");
const version: string = JSON.parse(readFileSync(join(__dirname, "..", "package.json"), "utf8")).version;
const dir = mkdtempSync(join(tmpdir(), "site-test-"));
const pagesUrl = "https://example.github.io/openpane";
const repositoryUrl = "https://github.com/example/openpane";

function generate(...args: string[]): string {
  execFileSync(process.execPath, [script, ...args, "--out", dir], { stdio: "pipe" });
  return readFileSync(join(dir, "index.html"), "utf8");
}

function attributes(page: string, name: string): string[] {
  return [...page.matchAll(new RegExp(`\\s${name}="([^"]*)"`, "g"))].map((match) => match[1]);
}

afterAll(() => rmSync(dir, { recursive: true, force: true }));

describe("landing page generation", () => {
  it("fills in the version, the site origin and the repository links", () => {
    const page = generate(pagesUrl, `${repositoryUrl}/`);
    expect(page).not.toMatch(/\{\{/);
    expect(page).toContain(`Version ${version}`);
    expect(page).toContain("<code>https://example.github.io</code>");
    expect(page).toContain(`href="${repositoryUrl}/releases/latest"`);
    expect(page).toContain(`href="${repositoryUrl}#use-the-hosted-version"`);
  });

  it("links the downloads to the files the release puts next to it", () => {
    const page = generate(pagesUrl, repositoryUrl);
    const downloads = [...page.matchAll(/<a[^>]*href="([^"]+)"[^>]*\sdownload>/g)].map((match) => match[1]);
    expect(downloads.sort()).toEqual(["Install-OpenPane.cmd", "Uninstall-OpenPane.cmd", "manifest.xml"]);
    const release = readFileSync(join(__dirname, "..", ".github", "workflows", "release.yml"), "utf8");
    expect(release).toContain("--out dist/manifest.xml");
    expect(release).toMatch(/installer:windows -- .* --out dist/);
  });

  it("loads nothing from another site and runs no script", () => {
    const page = generate(pagesUrl, repositoryUrl);
    expect(page).not.toMatch(/<script/i);
    expect(page).toContain("default-src 'none'");
    for (const source of [...attributes(page, "src"), ...attributes(page, "srcset")]) {
      expect(source).not.toMatch(/^[a-z]+:|^\/\//i);
    }
    const external = attributes(page, "href").filter((href) => /^https?:/.test(href));
    for (const href of external) expect(href.startsWith(repositoryUrl)).toBe(true);
  });

  it("copies the light and dark logos that the page shows", () => {
    const page = generate(pagesUrl, repositoryUrl);
    for (const name of ["openpane-logo.svg", "openpane-logo-dark.svg"]) {
      expect(page).toContain(`"${name}"`);
      expect(existsSync(join(dir, name))).toBe(true);
    }
  });

  it("escapes the values it writes into the page", () => {
    const page = generate(pagesUrl, "https://github.com/example/open'pane");
    expect(page).toContain("https://github.com/example/open&#39;pane/releases/latest");
    expect(page).not.toContain("open'pane");
  });

  it("refuses URLs that are not https", () => {
    for (const args of [
      ["http://example.github.io/openpane", repositoryUrl],
      [pagesUrl, "http://github.com/example/openpane"],
      ["not a url", repositoryUrl],
      [pagesUrl],
    ]) {
      expect(() => generate(...args)).toThrow();
    }
  });
});
