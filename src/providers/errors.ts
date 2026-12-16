/* global URL */

export type ProviderErrorKind =
  | "unauthorized"
  | "forbidden"
  | "not_found"
  | "network"
  | "mixed_content"
  | "http"
  | "aborted"
  | "tools_unsupported"
  | "bad_response";

export class ProviderError extends Error {
  readonly kind: ProviderErrorKind;
  readonly status?: number;
  /** Text streamed before the error, if any (used when a request is aborted mid-reply). */
  readonly partialContent?: string;

  constructor(
    kind: ProviderErrorKind,
    message: string,
    options: { status?: number; partialContent?: string } = {}
  ) {
    super(message);
    this.name = "ProviderError";
    this.kind = kind;
    this.status = options.status;
    this.partialContent = options.partialContent;
  }
}

export function isAbortError(error: unknown): boolean {
  if (error instanceof ProviderError) return error.kind === "aborted";
  return (
    typeof error === "object" &&
    error !== null &&
    (error as { name?: string }).name === "AbortError"
  );
}

const TOOLS_UNSUPPORTED_PATTERNS = [
  /(not support|unsupported|does not support|not available|not enabled)[\s\S]*\b(tools?|tool_choice|functions?|function calling)\b/i,
  /\b(tools?|tool_choice|functions?|function calling)\b[\s\S]*(not supported|unsupported|is not available|not enabled)/i,
];

/** True when an error message from a gateway says the model cannot take `tools`. */
export function looksLikeToolsUnsupported(message: string): boolean {
  return TOOLS_UNSUPPORTED_PATTERNS.some((pattern) => pattern.test(message));
}

export function extractErrorMessage(body: string): string {
  try {
    const parsed = JSON.parse(body) as {
      error?: { message?: unknown } | string;
      message?: unknown;
      detail?: unknown;
    };
    if (typeof parsed.error === "string") return parsed.error;
    if (parsed.error && typeof parsed.error.message === "string") return parsed.error.message;
    if (typeof parsed.message === "string") return parsed.message;
    if (typeof parsed.detail === "string") return parsed.detail;
  } catch {
    // not JSON, fall through
  }
  return body.trim().slice(0, 500);
}

/** Maps an HTTP error response to a ProviderError with a message a user can act on. */
export function errorFromResponse(
  status: number,
  body: string,
  context: { withTools?: boolean } = {}
): ProviderError {
  const detail = extractErrorMessage(body);
  if (status === 401) {
    return new ProviderError(
      "unauthorized",
      "Authentication failed (401). Check your token in Settings.",
      { status }
    );
  }
  if (status === 403) {
    return new ProviderError(
      "forbidden",
      `Access denied (403). Your token is not allowed to use this resource.${detail ? ` ${detail}` : ""}`,
      { status }
    );
  }
  if (context.withTools && status >= 400 && looksLikeToolsUnsupported(detail)) {
    return new ProviderError(
      "tools_unsupported",
      detail || "This model does not support tool calling.",
      { status }
    );
  }
  if (status === 404) {
    return new ProviderError(
      "not_found",
      `Not found (404). Check the base URL: it usually ends with /v1.${detail ? ` ${detail}` : ""}`,
      { status }
    );
  }
  return new ProviderError(
    "http",
    `The gateway returned an error (${status})${detail ? `: ${detail}` : "."}`,
    { status }
  );
}

/** Maps a fetch() rejection (no HTTP response at all) to a ProviderError. */
export function errorFromFetchFailure(
  error: unknown,
  baseUrl: string,
  pageProtocol: string | undefined,
  pageOrigin?: string
): ProviderError {
  if (isAbortError(error)) return new ProviderError("aborted", "Request stopped.");
  let target: URL | undefined;
  try {
    target = new URL(baseUrl);
  } catch {
    target = undefined;
  }
  if (
    target &&
    target.protocol === "http:" &&
    pageProtocol === "https:" &&
    !isLoopbackHost(target.hostname)
  ) {
    return new ProviderError(
      "mixed_content",
      "The browser blocked this request because the add-in runs on https:// and the base URL uses http:// (mixed content). Use an https:// gateway URL."
    );
  }
  const where = target ? target.origin : baseUrl;
  const running =
    target && isLoopbackHost(target.hostname)
      ? "Check that the server is running on this computer."
      : "Check the address, and that the server is running and reachable from this network.";
  const origin = pageOrigin && pageOrigin !== "null" ? pageOrigin : "this add-in's origin";
  return new ProviderError(
    "network",
    `Could not reach ${where}. ${running} The server must also allow requests from ${origin} (CORS).`
  );
}

export function isLoopbackHost(hostname: string): boolean {
  const host = hostname.toLowerCase();
  return host === "localhost" || host === "127.0.0.1" || host === "[::1]" || host === "::1";
}
