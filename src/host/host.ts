import type { HostToolset } from "../tools/common";
import { createExcelToolset } from "../tools/excel";
import { createPowerPointToolset } from "../tools/powerpoint";
import { createWordToolset } from "../tools/word";

/* global Excel, Word, PowerPoint */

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

/** Tool set for the running host. Office.js globals are only touched here and in tools/. */
export function toolsetForHost(host: HostKind): HostToolset {
  switch (host) {
    case "excel":
      return createExcelToolset((batch) => Excel.run(batch));
    case "word":
      return createWordToolset((batch) => Word.run(batch));
    case "powerpoint":
      return createPowerPointToolset((batch) => PowerPoint.run(batch));
    default:
      return { hostName: "Office", tools: [], readSelection: async () => "" };
  }
}
