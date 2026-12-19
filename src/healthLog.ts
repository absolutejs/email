// What the package saw while it ran, for the checks in `@absolutejs/email/health`:
// sends, mailbox reads (Gmail, Microsoft 365, IMAP, Resend), push
// subscriptions and inbound webhooks.
//
// The log is per process and lives on `globalThis` under a registered symbol,
// so every bundled entry point shares one log.

export type EmailHealthSeries = "inbound" | "mailbox" | "sending" | "subscriptions";

export type EmailHealthEvent = {
  at: number;
  /** False only for a failure that counts against the series' health. */
  ok: boolean;
  /** What happened: "success", "authentication", "permission", "rate-limited",
   *  "outage", "network", "rejected", … */
  kind: string;
  error?: string;
  /** Extra facts the check shows, e.g. the provider. */
  detail?: Record<string, string>;
};

type EmailHealthLog = {
  lastSuccess: Map<string, number>;
  series: Map<EmailHealthSeries, EmailHealthEvent[]>;
  /** Push subscriptions by provider and id: when each one runs out. */
  subscriptions: Map<string, { expiresAt: number; provider: string }>;
};

const RETENTION_MS = 60 * 60_000;
const MAX_EVENTS = 500;
const MAX_ERROR_LENGTH = 300;
const SUCCESS_SPACING_MS = 1_000;
const HTTP_UNAUTHORIZED = 401;
const HTTP_FORBIDDEN = 403;
const HTTP_TOO_MANY = 429;
const HTTP_SERVER_ERROR = 500;
const STATE = Symbol.for("@absolutejs/email/health-log");

const isLog = (value: unknown): value is EmailHealthLog =>
  value instanceof Object &&
  Reflect.get(value, "series") instanceof Map &&
  Reflect.get(value, "subscriptions") instanceof Map;

const sharedLog = () => {
  const existing: unknown = Reflect.get(globalThis, STATE);
  if (isLog(existing)) return existing;
  const fresh: EmailHealthLog = {
    lastSuccess: new Map(),
    series: new Map(),
    subscriptions: new Map(),
  };
  Reflect.set(globalThis, STATE, fresh);

  return fresh;
};

const log = sharedLog();

const describeError = (error: unknown) => {
  let message = "unknown error";
  if (error instanceof Error) ({ message } = error);
  else if (typeof error === "string") message = error;

  return message.length > MAX_ERROR_LENGTH
    ? `${message.slice(0, MAX_ERROR_LENGTH - 3)}...`
    : message;
};

const append = (series: EmailHealthSeries, event: EmailHealthEvent) => {
  const events = log.series.get(series) ?? [];
  events.push(event);
  const oldest = event.at - RETENTION_MS;
  log.series.set(
    series,
    events.filter((entry) => entry.at >= oldest).slice(-MAX_EVENTS),
  );
};

/** What an HTTP status means for the account: a refused key or permission
 *  lasts until someone reconnects; a rate limit or outage passes. */
export const emailStatusKind = (status: number) => {
  if (status === 0) return "network";
  if (status === HTTP_UNAUTHORIZED) return "authentication";
  if (status === HTTP_FORBIDDEN) return "permission";
  if (status === HTTP_TOO_MANY) return "rate-limited";
  if (status >= HTTP_SERVER_ERROR) return "outage";

  return "rejected";
};

/** The same for a thrown error, read from its words: the package's own
 *  errors carry the status, IMAP servers name a failed login. */
export const emailErrorKind = (error: unknown) => {
  const message = describeError(error);
  if (/AUTHENTICATIONFAILED|authentication failed|invalid credentials|LOGIN failed|invalid_grant/iu.test(message))
    return "authentication";
  const status = /\b(4\d\d|5\d\d)\b/u.exec(message)?.[1];
  if (status) return emailStatusKind(Number(status));
  if (/ETIMEDOUT|ECONNREFUSED|ECONNRESET|ENOTFOUND|timed out|connection closed/iu.test(message))
    return "network";

  return "error";
};

export const recordEmailSuccess = (
  series: EmailHealthSeries,
  detail?: Record<string, string>,
  when = Date.now(),
) => {
  const key = `${series}:${detail?.["provider"] ?? ""}`;
  const last = log.lastSuccess.get(key);
  if (last !== undefined && when - last < SUCCESS_SPACING_MS) return;
  log.lastSuccess.set(key, when);
  append(series, { at: when, kind: "success", ok: true, ...(detail && { detail }) });
};

export const recordEmailFailure = (
  series: EmailHealthSeries,
  kind: string,
  error?: unknown,
  detail?: Record<string, string>,
  when = Date.now(),
) => {
  // The first success after a failure must be kept however soon it comes, or
  // scattered failures on a busy app would read as failures in a row.
  log.lastSuccess.delete(`${series}:${detail?.["provider"] ?? ""}`);
  append(series, {
    at: when,
    kind,
    ok: false,
    ...(error !== undefined && { error: describeError(error) }),
    ...(detail && { detail }),
  });
};

/** A push subscription was created or renewed and now runs until `expiresAt`. */
export const recordEmailSubscription = (
  provider: string,
  id: string,
  expiresAt: number,
) => log.subscriptions.set(`${provider}:${id}`, { expiresAt, provider });

export const emailHealthEvents = (series: EmailHealthSeries) =>
  log.series.get(series) ?? [];

export const emailSubscriptions = () => [...log.subscriptions.values()];

/** Forget everything recorded, for tests. */
export const clearEmailHealthLog = () => {
  log.series.clear();
  log.lastSuccess.clear();
  log.subscriptions.clear();
};

/** The same mailbox reader, with each read's outcome recorded. */
export const observeMailboxReads = <
  TClient extends { listMessages: (...args: never[]) => unknown },
>(
  provider: string,
  client: TClient,
) => {
  const listMessages = async (...args: Parameters<TClient["listMessages"]>) => {
    try {
      const result: unknown = await client.listMessages(...args);
      recordEmailSuccess("mailbox", { provider });

      return result;
    } catch (error) {
      recordEmailFailure("mailbox", emailErrorKind(error), error, { provider });
      throw error;
    }
  };

  return { ...client, listMessages } as TClient;
};
