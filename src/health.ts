/**
 * `@absolutejs/email/health` — the email package's own health checks, for
 * `@absolutejs/health`. Each check is described, so a status page can import
 * it: what it is called, what a failure means for the people using the app,
 * and whether the public sees it.
 *
 *   const checker = createHealthChecker({ checks: createEmailHealthChecks() });
 *
 * Nothing to wire: every Gmail send, mailbox read (Gmail, Microsoft 365, IMAP,
 * Resend), push subscription and inbound webhook is recorded as it happens.
 * Quiet is never broken: an app that hasn't sent or read mail has no evidence
 * against it and passes. A check fails on what happened: a provider refusing
 * the account's credentials, sends or reads that keep failing, a push
 * subscription that ran out without being renewed.
 */
import type {
  CheckResult,
  HealthCheckDefinition,
  HealthDescription,
  HealthStatus,
} from "@absolutejs/health";
import {
  emailHealthEvents,
  emailSubscriptions,
  type EmailHealthEvent,
  type EmailHealthSeries,
} from "./healthLog";

export { clearEmailHealthLog, type EmailHealthEvent } from "./healthLog";

export type EmailHealthCheckName =
  | "email_sending"
  | "email_mailbox_reads"
  | "email_push_subscriptions"
  | "email_inbound_webhooks";

export type EmailHealthOptions = {
  /** Suggested status page heading for the public checks. */
  group?: string;
  /** The window failures are counted over. Default 5 min. */
  windowMs?: number;
  /** Failures in a row, with no success between, that fail a check. Default 3. */
  failAfter?: number;
  /** After the checks are created, how long a failing check passes (with
   *  `observed.wouldBe`). Default 2 min. */
  graceMs?: number;
  /** Leave out checks for parts the app doesn't use. */
  exclude?: readonly EmailHealthCheckName[];
  /** Per check: change its title, impact, audience, group or summary. */
  describe?: Partial<Record<EmailHealthCheckName, Partial<HealthDescription>>>;
  /** Clock, for tests. */
  now?: () => number;
};

const SOURCE = "@absolutejs/email";
const MINUTE = 60_000;
const DEFAULT_WINDOW_MS = 5 * MINUTE;
const DEFAULT_GRACE_MS = 2 * MINUTE;
const DEFAULT_FAIL_AFTER = 3;

/* Failures that last until someone reconnects the account. */
const BLOCKING: Record<string, string> = {
  authentication: "refuses the account's credentials",
  permission: "denies the account permission",
};

const verdict = (
  status: HealthStatus,
  message: string,
  observed?: Record<string, unknown>,
): CheckResult => ({ message, status, ...(observed && { observed }) });

const failuresInRow = (events: readonly EmailHealthEvent[]) => {
  let count = 0;
  for (let index = events.length - 1; index >= 0; index -= 1) {
    const event = events[index];
    if (event?.kind === "success") break;
    if (event && !event.ok) count += 1;
  }

  return count;
};

const plural = (count: number, word: string) =>
  `${count} ${word}${count === 1 ? "" : "s"}`;

const providerOf = (event: EmailHealthEvent | undefined) =>
  event?.detail?.["provider"] ?? "The provider";

export const createEmailHealthChecks = (options: EmailHealthOptions = {}) => {
  const now = options.now ?? Date.now;
  const createdAt = now();
  const windowMs = options.windowMs ?? DEFAULT_WINDOW_MS;
  const failAfter = options.failAfter ?? DEFAULT_FAIL_AFTER;
  const graceMs = options.graceMs ?? DEFAULT_GRACE_MS;
  const excluded = new Set(options.exclude ?? []);
  const minutes = `${windowMs / MINUTE} min`;
  const inWindow = (series: EmailHealthSeries) =>
    emailHealthEvents(series).filter((event) => event.at >= now() - windowMs);

  const graced = (result: CheckResult): CheckResult =>
    result.status !== "pass" && now() - createdAt < graceMs
      ? verdict("pass", `Starting: ${result.message}`, {
          ...result.observed,
          wouldBe: result.status,
        })
      : result;

  const checks: HealthCheckDefinition[] = [];
  const add = (
    name: EmailHealthCheckName,
    description: HealthDescription,
    check: () => CheckResult,
  ) => {
    if (excluded.has(name)) return;
    checks.push({
      check: async () => graced(check()),
      describe: {
        ...(options.group &&
          description.audience === "public" && { group: options.group }),
        ...description,
        ...options.describe?.[name],
        source: SOURCE,
      },
      kind: "readiness",
      name,
    });
  };

  /* Per provider, newest last: a refused credential still in force (nothing
   * from that provider has succeeded since) fails at once; otherwise
   * `failAfter` failures in a row fail and fewer warn. Rate limits only warn. */
  const accountVerdict = (
    series: EmailHealthSeries,
    working: string,
    failed: string,
  ) => {
    const events = inWindow(series);
    const failures = events.filter((event) => !event.ok);
    const byProvider = new Map<string, EmailHealthEvent[]>();
    for (const event of events)
      byProvider.set(providerOf(event), [...(byProvider.get(providerOf(event)) ?? []), event]);
    const blocked = [...byProvider.values()]
      .map((list) => list.findLast((event) => event.kind === "success" || !event.ok))
      .find((last) => last && !last.ok && last.kind in BLOCKING);
    const inRow = Math.max(
      0,
      ...[...byProvider.values()].map((list) =>
        failuresInRow(list.filter((event) => event.kind !== "rate-limited")),
      ),
    );
    const observed = {
      failures: failures.length,
      failuresInRow: inRow,
      rateLimited: failures.filter((event) => event.kind === "rate-limited").length,
      successes: events.filter((event) => event.kind === "success").length,
      windowMs,
    };
    if (failures.length === 0) return verdict("pass", working, observed);
    if (blocked)
      return verdict(
        "fail",
        `${providerOf(blocked)} ${BLOCKING[blocked.kind]}${blocked.error ? `: ${blocked.error}` : ""}. Reconnect the account.`,
        { ...observed, blockedBy: blocked.kind, provider: providerOf(blocked) },
      );
    const last = failures.at(-1);
    if (inRow >= failAfter)
      return verdict(
        "fail",
        `${failed}: ${plural(inRow, "failure")} in a row${last?.error ? `: ${last.error}` : ""}`,
        observed,
      );

    return verdict(
      "warn",
      `${failed} ${plural(failures.length, "time")} in the last ${minutes}${last?.kind === "rate-limited" ? " (rate limited)" : ""}`,
      observed,
    );
  };

  add(
    "email_sending",
    {
      audience: "public",
      impact: "partial_outage",
      summary:
        "Emails the app sends don't go out: the provider refuses the account or keeps failing.",
      title: "Email sending",
    },
    () => accountVerdict("sending", "Emails are going out", "Sending failed"),
  );

  add(
    "email_mailbox_reads",
    {
      audience: "public",
      impact: "degraded",
      summary:
        "Connected inboxes stop syncing: Gmail, Microsoft 365, IMAP or Resend refuses the account or keeps failing.",
      title: "Inbox sync",
    },
    () =>
      accountVerdict("mailbox", "Mailboxes are being read", "Mailbox reads failed"),
  );

  add(
    "email_push_subscriptions",
    {
      audience: "team",
      impact: "degraded",
      summary:
        "New mail stops arriving on its own: a Gmail watch or Microsoft Graph subscription failed to renew or ran out.",
      title: "Inbox push subscriptions",
    },
    () => {
      const expired = emailSubscriptions().filter(
        (subscription) => subscription.expiresAt <= now(),
      );
      const active = emailSubscriptions().length - expired.length;
      const events = inWindow("subscriptions");
      const failures = events.filter((event) => !event.ok);
      const inRow = failuresInRow(events);
      const observed = { active, expired: expired.length, failures: failures.length, windowMs };
      if (expired.length > 0) {
        const providers = [...new Set(expired.map((entry) => entry.provider))].join(", ");

        return verdict(
          "fail",
          `${plural(expired.length, "push subscription")} ran out without being renewed (${providers}): new mail won't arrive until it is`,
          observed,
        );
      }
      if (failures.length === 0)
        return verdict(
          "pass",
          active > 0 ? `${plural(active, "push subscription")} active` : "No push subscriptions to watch",
          observed,
        );
      const last = failures.at(-1);
      if (inRow >= failAfter)
        return verdict(
          "fail",
          `${providerOf(last)} push subscription renewals failed ${plural(inRow, "time")} in a row`,
          observed,
        );

      return verdict(
        "warn",
        `${plural(failures.length, "push subscription renewal")} failed in the last ${minutes}`,
        observed,
      );
    },
  );

  add(
    "email_inbound_webhooks",
    {
      audience: "team",
      impact: "degraded",
      summary:
        "Inbound mail notifications are rejected. A few among accepted ones is noise; nothing but rejections means the webhook's client state or payload format is wrong.",
      title: "Inbound email webhooks",
    },
    () => {
      const events = inWindow("inbound");
      const rejected = events.filter((event) => !event.ok);
      const inRow = failuresInRow(events);
      const observed = {
        accepted: events.filter((event) => event.kind === "success").length,
        rejected: rejected.length,
        rejectedInRow: inRow,
        windowMs,
      };
      if (rejected.length === 0)
        return verdict("pass", "Inbound notifications are accepted", observed);
      if (inRow >= failAfter)
        return verdict(
          "fail",
          `Every recent ${providerOf(rejected.at(-1))} notification was rejected (${plural(inRow, "notification")} in a row): check the webhook's client state and format`,
          observed,
        );

      return verdict(
        "warn",
        `${plural(rejected.length, "notification")} rejected in the last ${minutes}`,
        observed,
      );
    },
  );

  return checks;
};
