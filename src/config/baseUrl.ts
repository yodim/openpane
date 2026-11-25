/* global URL */

import { isLoopbackHost } from "../providers/errors";

export type BaseUrlValidation = { ok: true; url: string } | { ok: false; error: string };

export const HTTP_REFUSED_MESSAGE =
  "http:// base URLs are only allowed for localhost. The add-in runs on https://, and browsers block requests " +
  "from an https:// page to an http:// address (mixed content). Use an https:// URL for your gateway.";

/** Validates and normalises a base URL (trims it and removes trailing slashes). */
export function validateBaseUrl(input: string): BaseUrlValidation {
  const trimmed = input.trim();
  if (trimmed === "")
    return { ok: false, error: "Enter the base URL of your OpenAI-compatible endpoint." };
  let url: URL;
  try {
    url = new URL(trimmed);
  } catch {
    return { ok: false, error: "This is not a valid URL. Example: https://gateway.example.com/v1" };
  }
  if (url.protocol === "http:") {
    if (!isLoopbackHost(url.hostname)) return { ok: false, error: HTTP_REFUSED_MESSAGE };
  } else if (url.protocol !== "https:") {
    return { ok: false, error: "The base URL must start with https://" };
  }
  if (url.username || url.password) {
    return { ok: false, error: "Do not put credentials in the URL. Use the token field instead." };
  }
  if (url.search || url.hash) {
    return { ok: false, error: "The base URL must not contain a query string or fragment." };
  }
  return { ok: true, url: trimmed.replace(/\/+$/, "") };
}
