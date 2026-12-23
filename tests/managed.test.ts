import { test, expect } from "bun:test";
import { generateKeyPair, SignJWT } from "jose";
import { Webhook } from "svix";
import { Pool } from "pg";
import {
  createPostgresToolLedger,
  TOOL_LEDGER_SCHEMA_SQL,
  createPostgresTransactionRunner,
} from "@absolutejs/reliability";
import {
  createMicrosoftGraphEmailClient,
  createInMemoryEmailSyncStateStore,
  sendGmailMessage,
  ingestEmailWebhook,
  createPostgresEmailPageStore,
  EMAIL_SYNC_SQL,
  syncEmailPage,
} from "../src";
import { readImapPage } from "../src/imapSession";
import { fixture } from "./fixture";

test("IMAP pages progress from the committed UID and invalidate changed UIDVALIDITY", async () => {
  const mock = {
    mailbox: { uidValidity: 9n, exists: 6, uidNext: 7 },
    async *fetch(range) {
      const ids = Array.isArray(range)
        ? range
        : Array.from({ length: 6 }, (_, i) => i + 1).filter(
            (i) => i >= Number(range.split(":")[0]),
          );
      for (const uid of ids) yield { uid, size: 10 };
    },
  };
  const first = await readImapPage(mock, "9:1", 2, false, false);
  expect(first.items.map((x) => x.uid)).toEqual([2, 3]);
  expect(first.cursor).toBe("9:3");
  expect((await readImapPage(mock, first.cursor, 2, false, false)).cursor).toBe(
    "9:5",
  );
  for (const old of ["8:1", "1", "9:30"])
    expect((await readImapPage(mock, old, 2, false, false)).expired).toBe(true);
});
test("Graph rejects failed or incomplete pages, rechecks leases and requires resync on expiration", async () => {
  const access = fixture("microsoft");
  let calls = 0;
  const graph = createMicrosoftGraphEmailClient(access, async (_, init) => {
    expect(init.redirect).toBe("error");
    calls++;
    return new Response(null, { status: 410 });
  });
  expect((await graph.listDelta()).expired).toBe(true);
  expect((await graph.listDelta({ cursor: "invalid" })).expired).toBe(true);
  access.authorize = async () => false;
  await expect(graph.listDelta()).rejects.toThrow();
  expect(calls).toBe(1);
  for (const status of [401, 503, 200]) {
    await expect(
      createMicrosoftGraphEmailClient(fixture("microsoft"), async () =>
        Response.json({ value: [] }, { status }),
      ).listDelta(),
    ).rejects.toThrow();
  }
});
test("synthetic migration isolates tenants and rejects stale writers", async () => {
  const store = createInMemoryEmailSyncStateStore({ synthetic: true });
  const s = {
    tenant: "t",
    stream: "inbox",
    accountEmail: "a",
    provider: "gmail",
    revision: 1,
    cursor: "new",
  };
  await store.set(s);
  await expect(store.set({ ...s, cursor: "old" })).rejects.toThrow();
  expect(await store.get({ ...s, tenant: "other" })).toBeNull();
});
const owner = {
  tenant: "tenant",
  mailbox: "mailbox",
  provider: "gmail" as const,
};
const grant = { authorizationId: "grant", expiresAt: Date.now() + 120000 };
const opts = {
  owner,
  ledger: { durable: true, execute: (_, run) => run("op") },
  authorize: async () => grant,
  handle: async (_, notice) => expect(notice).toEqual({ kind: "sync" }),
};
const request = (body, headers = {}) =>
  new Request("https://fixture.invalid", {
    method: "POST",
    headers,
    body: typeof body === "string" ? body : JSON.stringify(body),
  });
test("Gmail OIDC and Graph validation tokens authenticate scoped sync hints only", async () => {
  const { privateKey, publicKey } = await generateKeyPair("RS256");
  const sign = (payload, iss) =>
    new SignJWT(payload)
      .setProtectedHeader({ alg: "RS256" })
      .setIssuer(iss)
      .setSubject("subject")
      .setAudience("app")
      .setIssuedAt()
      .setNotBefore("0s")
      .setExpirationTime("5m")
      .sign(privateKey);
  const base = {
    audience: "app",
    keys: async () => publicKey,
    subscription: "s",
  };
  const gmail = {
    ...opts,
    binding: {
      ...base,
      provider: "gmail",
      serviceAccount: "svc",
      accountEmail: "m@example.test",
    },
  };
  const token = await sign(
    { email_verified: true, email: "svc" },
    "https://accounts.google.com",
  );
  const headers = { authorization: "Bearer " + token };
  const body = {
    subscription: "s",
    message: {
      messageId: "m",
      data: Buffer.from(
        JSON.stringify({ emailAddress: "m@example.test" }),
      ).toString("base64"),
    },
  };
  expect(await ingestEmailWebhook(request(body, headers), gmail)).toEqual({
    accepted: true,
  });
  await expect(ingestEmailWebhook(request(body), gmail)).rejects.toThrow();
  await expect(
    ingestEmailWebhook(
      request({ ...body, subscription: "other" }, headers),
      gmail,
    ),
  ).rejects.toThrow();
  const ms = {
    ...opts,
    owner: { ...owner, provider: "microsoft" },
    binding: {
      ...base,
      provider: "microsoft",
      directoryId: "d",
      clientState: "state",
    },
  };
  const item = {
    clientState: "state",
    tenantId: "d",
    subscriptionId: "s",
    resource: "message",
    changeType: "updated",
    encryptedContent: { encryptionCertificateId: "cert", data: "encrypted" },
  };
  const validationTokens = [
    await sign(
      { tid: "d", ver: "2.0", azp: "0bf30f3b-4a52-48df-9a82-234910c4a086" },
      "https://login.microsoftonline.com/d/v2.0",
    ),
  ];
  expect(
    await ingestEmailWebhook(request({ value: [item], validationTokens }), ms),
  ).toEqual({ accepted: true });
  await expect(
    ingestEmailWebhook(request({ value: [item] }), ms),
  ).rejects.toThrow();
  await expect(
    ingestEmailWebhook(
      request({
        value: [item, { ...item, clientState: "other" }],
        validationTokens,
      }),
      ms,
    ),
  ).rejects.toThrow();
});
const secret = "whsec_" + Buffer.alloc(32, 1).toString("base64");
const recipient = "a@example.test";
const resend = {
  ...opts,
  owner: { ...owner, provider: "resend" },
  binding: { provider: "resend", secret, recipient },
};
function signed(extra = "", change = false) {
  const text = JSON.stringify({
    type: "email.received",
    data: {
      email_id: "in",
      subject: "hello" + extra,
      from: "b@example.test",
      to: [recipient],
    },
  });
  const now = new Date();
  return request(text + (change ? " " : ""), {
    "svix-id": "event",
    "svix-timestamp": String(Math.floor(+now / 1000)),
    "svix-signature": new Webhook(secret).sign("event", now, text),
  });
}
test("Svix verifies the exact bytes and enforces size and recipient", async () => {
  const options = {
    ...resend,
    handle: async (_, n) => expect(n.kind).toBe("received"),
  };
  await ingestEmailWebhook(signed(), options);
  await expect(ingestEmailWebhook(signed("", true), options)).rejects.toThrow();
  await expect(
    ingestEmailWebhook(request(" ".repeat(524289)), options),
  ).rejects.toThrow();
  await expect(
    ingestEmailWebhook(signed(), {
      ...options,
      binding: { ...resend.binding, recipient: "other" },
    }),
  ).rejects.toThrow();
});
test.skipIf(!process.env.EMAIL_DRILL_DATABASE)(
  "Postgres atomic migration, concurrent acceptance, failed commits, reviewed sends and inbound deduplication",
  async () => {
    const pool = new Pool({
      connectionString: process.env.EMAIL_DRILL_DATABASE,
      max: 4,
    });
    try {
      const runner = createPostgresTransactionRunner(pool);
      await pool.query(TOOL_LEDGER_SCHEMA_SQL);
      await pool.query(EMAIL_SYNC_SQL);
      await pool.query(EMAIL_SYNC_SQL);
      await pool.query("create table accepted(id int)");
      let fail = true;
      const store = createPostgresEmailPageStore({
        runner,
        codec: {
          seal: async (v) => "fixture-" + v,
          open: async (v) => v.slice(8),
        },
        authorize: async () => true,
        accept: async (tx, _, r) => {
          await tx.query("insert into accepted values($1)", [r]);
          if (fail) throw Error("rollback");
        },
      });
      const s = { ...owner, stream: "inbox" };
      const page = { cursor: "12", messages: ["a"] };
      await expect(store.commit(s, 0, page)).rejects.toThrow();
      expect((await store.inspect(s)).revision).toBe(0);
      fail = false;
      expect(
        (
          await Promise.allSettled([
            store.commit(s, 0, page),
            store.commit(s, 0, page),
          ])
        ).filter((x) => x.status === "fulfilled"),
      ).toHaveLength(1);
      expect((await pool.query("select * from accepted")).rowCount).toBe(1);
      expect((await store.inspect({ ...s, tenant: "two" })).revision).toBe(0);
      await syncEmailPage(s, store, async () => ({
        expired: true,
        messages: [],
      }));
      await expect(syncEmailPage(s, store, async () => page)).rejects.toThrow(
        "review",
      );
      const evidence = { actor: "op", reason: "verified", evidence: "receipt" };
      await store.reset(s, 2, { ...evidence, baseline: "20" });
      expect((await store.inspect(s)).cursor).toBe("20");
      const results = new Map();
      let lose = false;
      const open = () =>
        createPostgresToolLedger({
          runner,
          tenant: "tenant",
          account: "mailbox",
          results: {
            save: async (k, v) => {
              if (lose) throw Error("lost");
              results.set(k, v);
            },
            load: async (k) => results.get(k),
          },
        });
      const msg = {
        messageId: "<msg@example.test>",
        from: recipient,
        to: ["b@example.test"],
        subject: "hello",
        text: "test",
      };
      let calls = 0;
      const receipt = {
        id: "id",
        threadId: "thread",
        messageId: msg.messageId,
      };
      const send = (authorizationId, change = {}, businessKey = "send") =>
        sendGmailMessage(
          { ...msg, ...change },
          {
            access: { ...fixture("gmail"), ...owner },
            ledger: open(),
            approve: async () => ({
              ...grant,
              authorizationId,
              tenant: "tenant",
              account: "mailbox",
              businessKey,
            }),
            fetch: async () => {
              calls++;
              return Response.json(receipt);
            },
          },
        );
      lose = true;
      await expect(send("a")).rejects.toThrow();
      lose = false;
      await expect(send("b")).rejects.toThrow();
      expect(calls).toBe(1);
      await open().resolve({
        ...evidence,
        businessKey: "send",
        reviewId: (await open().pending())[0].reviewId,
        decision: "confirm",
        result: receipt,
      });
      expect(await send("c")).toEqual(receipt);
      await expect(send("d", { text: "changed" })).rejects.toThrow();
      expect(calls).toBe(1);
      let handles = 0;
      const ingest = (authorizationId, extra = "") =>
        ingestEmailWebhook(signed(extra), {
          ...resend,
          authorize: async () => ({ ...grant, authorizationId }),
          ledger: open(),
          handle: async () => {
            handles++;
          },
        });
      await ingest("h1");
      await ingest("h2");
      await expect(ingest("h3", "different")).rejects.toThrow();
      expect(handles).toBe(1);
      lose = true;
      await expect(send("once", {}, "retry")).rejects.toThrow();
      lose = false;
      await open().resolve({
        ...evidence,
        businessKey: "retry",
        reviewId: (await open().pending())[0].reviewId,
        decision: "no-effect",
      });
      await expect(send("once", {}, "retry")).rejects.toThrow();
      await send("new", {}, "retry");
      expect(calls).toBe(3);
    } finally {
      await pool.end();
    }
  },
);
