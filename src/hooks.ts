import { createHash } from "node:crypto";
import { jwtVerify, type JWTVerifyGetKey } from "jose";
import { Webhook } from "svix";
import type { ToolLedger } from "@absolutejs/reliability";
import { scope, bytes, id, ensure, type EmailScope } from "./access";
import { parseGmailPubSubWebhook } from "./webhooks/gmail";
import { parseResendInboundWebhook } from "./webhooks/resend";
import type { InboundEmailMessage } from "./inbound";

export type EmailWebhookBinding =
  | {
      provider: "gmail";
      audience: string;
      keys: JWTVerifyGetKey;
      serviceAccount: string;
      subscription: string;
      accountEmail: string;
    }
  | {
      provider: "microsoft";
      audience: string;
      keys: JWTVerifyGetKey;
      directoryId: string;
      subscription: string;
      clientState: string;
    }
  | { provider: "resend"; secret: string; recipient: string };
export type EmailNotice =
  { kind: "sync" } | { kind: "received"; message: InboundEmailMessage };
export type EmailEvent = EmailScope & {
  stream: string;
  eventId: string;
  fingerprint: string;
};
export type EmailWebhookOptions = {
  owner: EmailScope;
  binding: EmailWebhookBinding;
  ledger: ToolLedger<{ accepted: true }>;
  authorize: (
    event: EmailEvent,
  ) => Promise<{ authorizationId: string; expiresAt: number }>;
  handle: (
    event: EmailEvent,
    notice: EmailNotice,
    operation: string,
  ) => Promise<void>;
};
const hash = (s: string | Buffer) =>
  createHash("sha256").update(s).digest("hex");
async function verify(request: Request, b: EmailWebhookBinding) {
  ensure(request.method === "POST");
  const raw = await bytes(
    request.body,
    512 * 1024,
    AbortSignal.any([request.signal, AbortSignal.timeout(10000)]),
  );
  const bodyText = new TextDecoder("utf-8", { fatal: true }).decode(raw);
  ensure(Buffer.from(bodyText).equals(raw));
  if (b.provider === "resend") {
    const eventId = request.headers.get("svix-id");
    ensure(id(eventId) && id(b.recipient) && id(b.secret));
    new Webhook(b.secret).verify(raw, {
      "svix-id": eventId,
      "svix-signature": request.headers.get("svix-signature") ?? "",
      "svix-timestamp": request.headers.get("svix-timestamp") ?? "",
    });
    const parsed = JSON.parse(bodyText);
    ensure(parsed.type === "email.received" && parsed.data);
    const message = parseResendInboundWebhook(parsed);
    ensure(
      message &&
        message.to.some((m) => m.address === b.recipient.toLowerCase()),
    );
    return {
      eventId,
      stream: b.recipient.toLowerCase(),
      fingerprint: hash(raw),
      notice: { kind: "received", message } as const,
    };
  }
  ensure(id(b.audience) && id(b.subscription) && typeof b.keys === "function");
  const body = JSON.parse(bodyText);
  if (b.provider === "gmail") {
    const header = request.headers.get("authorization");
    ensure(
      header?.startsWith("Bearer ") &&
        id(b.accountEmail) &&
        id(b.serviceAccount),
    );
    const { payload: p } = await jwtVerify(header!.slice(7), b.keys, {
      algorithms: ["RS256"],
      issuer: ["https://accounts.google.com", "accounts.google.com"],
      audience: b.audience,
      requiredClaims: ["exp", "iat", "sub"],
      maxTokenAge: "1h",
    });
    ensure(
      p.email_verified === true &&
        p.email === b.serviceAccount &&
        body.subscription === b.subscription &&
        id(body.message?.messageId),
    );
    const parsed = parseGmailPubSubWebhook(body);
    ensure(
      parsed?.emailAddress?.toLowerCase() === b.accountEmail.toLowerCase(),
    );
    return {
      eventId: body.message.messageId as string,
      stream: b.subscription,
      fingerprint: hash(raw),
      notice: { kind: "sync" } as const,
    };
  }
  ensure(
    b.provider === "microsoft" &&
      id(b.directoryId) &&
      id(b.clientState) &&
      Array.isArray(body.validationTokens) &&
      body.validationTokens.length === 1,
  );
  const { payload: p } = await jwtVerify(body.validationTokens[0], b.keys, {
    algorithms: ["RS256"],
    audience: b.audience,
    requiredClaims: ["exp", "iat", "nbf"],
    maxTokenAge: "2h",
  });
  const v2 = p.ver === "2.0";
  ensure(
    (v2 || p.ver === "1.0") &&
      p.tid === b.directoryId &&
      p.iss ===
        (v2
          ? "https://login.microsoftonline.com/" + b.directoryId + "/v2.0"
          : "https://sts.windows.net/" + b.directoryId + "/") &&
      (v2 ? p.azp : p.appid) === "0bf30f3b-4a52-48df-9a82-234910c4a086",
  );
  ensure(
    Array.isArray(body.value) &&
      body.value.length > 0 &&
      body.value.length <= 100,
  );
  for (const item of body.value)
    ensure(
      item?.tenantId === b.directoryId &&
        item.subscriptionId === b.subscription &&
        item.clientState === b.clientState &&
        id(item.resource) &&
        id(item.changeType) &&
        id(item.encryptedContent?.encryptionCertificateId) &&
        typeof item.encryptedContent?.data === "string" &&
        item.encryptedContent.data.length > 0,
    );
  const fingerprint = hash(JSON.stringify(body.value));
  return {
    eventId: fingerprint,
    stream: b.subscription,
    fingerprint,
    notice: { kind: "sync" } as const,
  };
}
export async function ingestEmailWebhook(
  request: Request,
  options: EmailWebhookOptions,
) {
  const owner = scope(options.owner),
    binding = { ...options.binding };
  ensure(
    owner.provider === binding.provider && options.ledger?.durable === true,
  );
  const { notice, ...identity } = await verify(request, binding).catch(() => {
    throw Error("Email notification rejected");
  });
  const event = { ...owner, ...identity };
  const businessKey = hash(
    JSON.stringify([
      "email.inbound",
      owner.provider,
      event.stream,
      event.eventId,
    ]),
  );
  const permit = async () => {
    const a = { ...(await options.authorize({ ...event })) };
    request.signal.throwIfAborted();
    ensure(
      id(a.authorizationId) &&
        Number.isSafeInteger(a.expiresAt) &&
        a.expiresAt > Date.now(),
    );
    return a;
  };
  const a = await permit();
  const result = await options.ledger.execute(
    {
      name: "email.inbound",
      approval: {
        tenant: owner.tenant,
        account: owner.mailbox,
        businessKey,
        authorizationId: a.authorizationId,
        expiresAt: a.expiresAt,
      },
      fingerprint: event.fingerprint,
      signal: request.signal,
    },
    async (key) => {
      const live = await permit();
      ensure(
        live.authorizationId === a.authorizationId &&
          live.expiresAt === a.expiresAt,
      );
      await options.handle({ ...event }, notice, key);
      return { accepted: true as const };
    },
  );
  ensure(result.accepted === true);
  return { accepted: true as const };
}
