import { expect } from "vitest";
import { AnyToolSpec, parseToolArguments, toToolDefinitions } from "../src/tools/common";

export function byName(tools: AnyToolSpec[], name: string): AnyToolSpec {
  const tool = tools.find((t) => t.name === name);
  if (!tool) throw new Error(`missing tool ${name}`);
  return tool;
}

/** Runs a tool the way the agent does: parse raw JSON arguments, then execute. */
export async function call(tools: AnyToolSpec[], name: string, args: Record<string, unknown> = {}) {
  const tool = byName(tools, name);
  return tool.execute(tool.parse(parseToolArguments(JSON.stringify(args))));
}

export function expectToolset(tools: AnyToolSpec[], read: string[], write: string[]) {
  expect(tools.filter((t) => t.kind === "read").map((t) => t.name)).toEqual(read);
  expect(tools.filter((t) => t.kind === "write").map((t) => t.name)).toEqual(write);
  for (const tool of tools) {
    if (tool.kind === "write") expect(tool.preview).toBeTypeOf("function");
  }
  const definitions = toToolDefinitions(tools);
  expect(
    definitions.every((d) => d.type === "function" && d.function.parameters.type === "object")
  ).toBe(true);
}
