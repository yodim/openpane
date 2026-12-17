import { HostToolset, RequirementCheck, supportedTools } from "../tools/common";
import { createExcelToolset } from "../tools/excel";
import { createPowerPointToolset } from "../tools/powerpoint";
import { createWordToolset } from "../tools/word";

/* global Excel, Office, Word, PowerPoint */

export type HostKind = "excel" | "word" | "powerpoint" | "unknown";

/** Maps the host reported by Office.onReady (an Office.HostType value such as "Excel") to a HostKind. */
export function detectHost(host: unknown): HostKind {
  switch (String(host ?? "").toLowerCase()) {
    case "excel":
      return "excel";
    case "word":
      return "word";
    case "powerpoint":
      return "powerpoint";
    default:
      return "unknown";
  }
}

/** Asks the running Office whether it supports a requirement set. */
export function officeRequirementCheck(set: string, version: string): boolean {
  return Office.context.requirements.isSetSupported(set, version);
}

/** Drops the tools the running Office cannot run, so a model never calls one that fails mid-task. */
export function withSupportedTools(
  toolset: HostToolset,
  isSupported: RequirementCheck
): HostToolset {
  const { trackChanges, ...rest } = toolset;
  let tracking = false;
  if (trackChanges) {
    try {
      tracking = isSupported(trackChanges.requires.set, trackChanges.requires.version);
    } catch {
      tracking = false;
    }
  }
  return {
    ...rest,
    tools: supportedTools(toolset.tools, isSupported),
    ...(tracking ? { trackChanges } : {}),
  };
}

/** Tool set for the running host. Office.js globals are only touched here and in tools/. */
export function toolsetForHost(
  host: HostKind,
  isSupported: RequirementCheck = officeRequirementCheck
): HostToolset {
  switch (host) {
    case "excel":
      return withSupportedTools(
        createExcelToolset((batch) => Excel.run(batch)),
        isSupported
      );
    case "word":
      return withSupportedTools(
        createWordToolset((batch) => Word.run(batch), isSupported),
        isSupported
      );
    case "powerpoint":
      return withSupportedTools(
        createPowerPointToolset((batch) => PowerPoint.run(batch), isSupported),
        isSupported
      );
    default:
      return { hostName: "Office", tools: [], readSelection: async () => "" };
  }
}
