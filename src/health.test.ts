import { fixture } from "../tests/fixture";
import { afterEach, describe, expect, test } from "bun:test";
import { createMicrosoftGraphEmailClient } from "./adapters/microsoft";
import { clearEmailHealthLog, createEmailHealthChecks } from "./health";
import {
  emailErrorKind,
  recordEmailFailure,
  recordEmailSubscription,
  recordEmailSuccess,
} from "./healthLog";
import { createGraphMailboxReader } from "./mailbox";
import { sendGmailMessage } from "./send";
import { parseGmailPubSubWebhook } from "./webhooks/gmail";
import { parseMicrosoftGraphWebhook } from "./webhooks/microsoft";

const MINUTE = 60_000;
let clock = Date.now();
const now = () => clock;
const run = (options: Parameters<typeof createEmailHealthChecks>[0] = {}) => {
  const checks = createEmailHealthChecks({ graceMs: 0, now, ...options });
  return async (name: string) => {
    const check = checks.find((entry) => entry.name === name);
    if (!check) throw new Error(`no check ${name}`);
    return check.check();
  };
};
const expiresAt = Date.now() + 60000;
const gate = {
  access: fixture("gmail"),
  ledger: { durable: true, execute: async (_, run) => run("id") },
  approve: async () => ({
    tenant: "test",
    account: "fixture",
    businessKey: "msg",
    authorizationId: "grant",
    expiresAt,
  }),
};
const email = {
  from: "a@example.com",
  messageId: "<m1@example.com>",
  subject: "Hi",
  text: "Hello",
  to: ["b@example.com"],
};
const answer =
  (status: number, body: unknown = {}) =>
  async () =>
    new Response(JSON.stringify(body), {
      headers: { "content-type": "application/json" },
      status,
    });

afterEach(() => {
  clearEmailHealthLog();
  clock = Date.now();
});

describe("createEmailHealthChecks", () => {
  test("four described checks; public ones carry the group", () => {
    const checks = createEmailHealthChecks({ group: "Email", now });
    expect(checks.map((check) => check.name)).toEqual([
      "email_sending",
      "email_mailbox_reads",
      "email_push_subscriptions",
      "email_inbound_webhooks",
    ]);
    for (const check of checks) {
      expect(check.describe?.source).toBe("@absolutejs/email");
      if (check.describe?.audience === "public")
        expect(check.describe.group).toBe("Email");
    }
  });

  test("quiet is not broken: no mail sent or read passes everything", async () => {
    const checks = createEmailHealthChecks({ graceMs: 0, now });
    const results = await Promise.all(checks.map((check) => check.check()));
    expect(results.map((result) => result.status)).toEqual([
      "pass",
      "pass",
      "pass",
      "pass",
    ]);
  });

  test("a send Gmail refuses with 401 fails at once and says to reconnect", async () => {
    const check = run();
    await sendGmailMessage(email, {
      ...gate,
      fetch: answer(200, { id: "1", threadId: "t" }),
    });
    expect((await check("email_sending")).status).toBe("pass");
    await expect(
      sendGmailMessage(email, { ...gate, fetch: answer(401) }),
    ).rejects.toThrow();
    const result = await check("email_sending");
    expect(result.status).toBe("fail");
    expect(result.message).toContain("Gmail refuses the account's credentials");
    expect(result.message).toContain("Reconnect");
  });

  test("a success after a refused credential clears the block; outages warn until three in a row", async () => {
    const check = run();
    await expect(
      sendGmailMessage(email, { ...gate, fetch: answer(403) }),
    ).rejects.toThrow();
    await sendGmailMessage(email, {
      ...gate,
      fetch: answer(200, { id: "1", threadId: "t" }),
    });
    await expect(
      sendGmailMessage(email, { ...gate, fetch: answer(503) }),
    ).rejects.toThrow();
    expect((await check("email_sending")).status).toBe("warn");
    for (let index = 0; index < 2; index += 1)
      await expect(
        sendGmailMessage(email, { ...gate, fetch: answer(502) }),
      ).rejects.toThrow();
    expect((await check("email_sending")).status).toBe("fail");
  });

  test("rate limits only warn, however many", async () => {
    const check = run();
    for (let index = 0; index < 6; index += 1)
      recordEmailFailure("mailbox", "rate-limited", "429", {
        provider: "Gmail",
      });
    const result = await check("email_mailbox_reads");
    expect(result.status).toBe("warn");
    expect(result.message).toContain("rate limited");
  });

  test("a Graph mailbox read refused with 401 fails, naming Microsoft 365", async () => {
    const check = run();
    const reader = createGraphMailboxReader({
      access: fixture("microsoft"),
      fetch: answer(401, { error: { code: "InvalidAuthenticationToken" } }),
    } as Parameters<typeof createGraphMailboxReader>[0]);
    await expect(reader.listMessages()).rejects.toThrow();
    const result = await check("email_mailbox_reads");
    expect(result.status).toBe("fail");
    expect(result.message).toContain("Microsoft 365");
  });

  test("one provider failing doesn't hide behind another's successes", async () => {
    const check = run();
    for (let index = 0; index < 3; index += 1) {
      recordEmailSuccess(
        "mailbox",
        { provider: "IMAP" },
        clock - 10_000 * index,
      );
      recordEmailFailure("mailbox", "outage", "503", { provider: "Gmail" });
    }
    expect((await check("email_mailbox_reads")).status).toBe("fail");
  });

  test("a push subscription that ran out without renewal fails; a renewed one passes", async () => {
    const check = run();
    const client = createMicrosoftGraphEmailClient(
      fixture("microsoft"),
      answer(201, {
        expirationDateTime: new Date(clock + 3 * MINUTE).toISOString(),
        id: "sub-1",
      }),
    );
    await client.createOrRenewSubscription({
      clientState: "s",
      expiration: new Date(clock + 3 * MINUTE),
      notificationUrl: "https://example.com/hook",
    });
    expect((await check("email_push_subscriptions")).message).toContain(
      "1 push subscription active",
    );
    clock += 4 * MINUTE;
    const expired = await check("email_push_subscriptions");
    expect(expired.status).toBe("fail");
    expect(expired.message).toContain("Microsoft 365");
    recordEmailSubscription("Microsoft 365", "sub-1", clock + 60 * MINUTE);
    expect((await check("email_push_subscriptions")).status).toBe("pass");
  });

  test("failed renewals warn, then fail three in a row", async () => {
    const check = run();
    const client = createMicrosoftGraphEmailClient(
      fixture("microsoft"),
      answer(500),
    );
    const renew = () =>
      client.createOrRenewSubscription({
        clientState: "s",
        expiration: new Date(clock + MINUTE),
        notificationUrl: "https://example.com/hook",
        subscriptionId: "sub-1",
      });
    await renew();
    expect((await check("email_push_subscriptions")).status).toBe("warn");
    await renew();
    await renew();
    expect((await check("email_push_subscriptions")).status).toBe("fail");
  });

  test("webhooks: wrong client state every time fails; stray junk among good ones warns", async () => {
    const check = run();
    parseMicrosoftGraphWebhook(
      { value: [{ clientState: "right", subscriptionId: "s" }] },
      "right",
    );
    parseGmailPubSubWebhook({ nonsense: true });
    expect((await check("email_inbound_webhooks")).status).toBe("warn");
    for (let index = 0; index < 3; index += 1)
      parseMicrosoftGraphWebhook(
        { value: [{ clientState: "wrong", subscriptionId: "s" }] },
        "right",
      );
    const result = await check("email_inbound_webhooks");
    expect(result.status).toBe("fail");
    expect(result.message).toContain("client state");
  });

  test("scattered failures among quick successes are not in a row", async () => {
    const check = run();
    for (let index = 0; index < 3; index += 1) {
      recordEmailSuccess("sending", { provider: "Gmail" }, clock + index * 10);
      recordEmailFailure(
        "sending",
        "outage",
        "503",
        { provider: "Gmail" },
        clock + index * 10 + 5,
      );
    }
    const result = await check("email_sending");
    expect(result.status).toBe("warn");
    expect(result.observed?.["failuresInRow"]).toBe(1);
  });

  test("startup grace: failing passes with what it would be", async () => {
    const checks = createEmailHealthChecks({ graceMs: 2 * MINUTE, now });
    recordEmailFailure("sending", "authentication", "401", {
      provider: "Gmail",
    });
    const result = await checks[0]?.check();
    expect(result?.status).toBe("pass");
    expect(result?.observed?.["wouldBe"]).toBe("fail");
  });

  test("errors are read for what they mean", () => {
    expect(
      emailErrorKind(new Error("Graph message list failed: 401 Unauthorized")),
    ).toBe("authentication");
    expect(
      emailErrorKind(
        new Error("Command failed: AUTHENTICATIONFAILED Invalid credentials"),
      ),
    ).toBe("authentication");
    expect(emailErrorKind(new Error("connect ETIMEDOUT 1.2.3.4:993"))).toBe(
      "network",
    );
    expect(emailErrorKind(new Error("Gmail search failed (503)"))).toBe(
      "outage",
    );
  });
});
