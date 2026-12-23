import {
  toolFingerprint,
  type ToolLedger,
  type ToolApproval,
} from "@absolutejs/reliability";
import { createHash } from "node:crypto";
import {
  type EmailAccess,
  type EmailScope,
  ensure,
  authorize,
  id,
  same,
  scope,
  bytes,
} from "./access";
import {
  emailStatusKind,
  recordEmailFailure,
  recordEmailSuccess,
} from "./healthLog";
/** Host-bound Gmail sending. The host supplies approvals, credential leases and durable
 * execution. There are deliberately no retries: Gmail has no send idempotency key. */
export type OutgoingEmail = {
  from: string;
  to: string[];
  subject: string;
  text: string;
  messageId: string;
  inReplyTo?: string;
  threadId?: string;
  attachments?: { name: string; contentType: string; bytes: Uint8Array }[];
};
const address = (value: string) => {
  if (
    !/^[a-zA-Z0-9.!#$%&'*+/=?^_`{|}~-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$/.test(
      value,
    ) ||
    value.length > 254
  )
    throw new Error("Invalid email address");
  return value;
};
const messageId = (value: string) => {
  if (!/^<[a-zA-Z0-9._-]+@[a-zA-Z0-9.-]+>$/.test(value) || value.length > 254)
    throw new Error("Invalid email message identity");
  return value;
};
const encodedHeader = (value: string) => {
  if (/[\r\n\x00-\x1f\x7f]/.test(value))
    throw new Error("Invalid email header");
  // Fold between UTF-8 code points; each encoded word stays within RFC 2047's limit.
  const pieces: string[] = [];
  let piece = "";
  for (const char of value) {
    if (Buffer.byteLength(piece + char) > 42) {
      pieces.push(piece);
      piece = "";
    }
    piece += char;
  }
  if (piece) pieces.push(piece);
  return pieces
    .map((part) => `=?UTF-8?B?${Buffer.from(part).toString("base64")}?=`)
    .join("\r\n ");
};
const base64Lines = (bytes: Uint8Array | string) =>
  Buffer.from(bytes)
    .toString("base64")
    .match(/.{1,76}/g)
    ?.join("\r\n") ?? "";
export const buildOutgoingMime = (input: OutgoingEmail): string => {
  if (
    !Array.isArray(input.to) ||
    input.to.length < 1 ||
    input.to.length > 20 ||
    !input.subject.trim() ||
    input.subject.length > 300 ||
    !input.text.trim() ||
    Buffer.byteLength(input.text) > 100000
  )
    throw new Error("Invalid outgoing email");
  const attachments = input.attachments ?? [];
  if (
    attachments.length > 5 ||
    attachments.reduce((n, a) => n + a.bytes.byteLength, 0) > 10 * 1024 * 1024
  )
    throw new Error("Email attachments exceed limit");
  const headers = [
    `From: ${address(input.from)}`,
    `To: ${input.to.map(address).join(", ")}`,
    `Subject: ${encodedHeader(input.subject)}`,
    `Message-ID: ${messageId(input.messageId)}`,
    "MIME-Version: 1.0",
  ];
  if (input.inReplyTo)
    headers.push(
      `In-Reply-To: ${messageId(input.inReplyTo)}`,
      `References: ${messageId(input.inReplyTo)}`,
    );
  if (
    input.threadId &&
    (!/^[a-zA-Z0-9_-]{1,200}$/.test(input.threadId) || !input.inReplyTo)
  )
    throw new Error("Replies require thread and message identities");
  const textPart = [
    "Content-Type: text/plain; charset=UTF-8",
    "Content-Transfer-Encoding: base64",
    "",
    base64Lines(input.text),
  ].join("\r\n");
  if (!attachments.length) return [...headers, textPart].join("\r\n");
  const boundary = `absolute_${crypto.randomUUID().replaceAll("-", "")}`;
  const parts = attachments.map((a) => {
    if (
      !/^[a-zA-Z0-9.+-]+\/[a-zA-Z0-9.+-]+$/.test(a.contentType) ||
      !a.name ||
      a.name.length > 200 ||
      /[\r\n\x00-\x1f\x7f]/.test(a.name)
    )
      throw new Error("Invalid email attachment");
    const name = encodeURIComponent(a.name).replaceAll("'", "%27");
    return [
      `Content-Type: ${a.contentType}`,
      `Content-Disposition: attachment; filename*=UTF-8''${name}`,
      "Content-Transfer-Encoding: base64",
      "",
      base64Lines(a.bytes),
    ].join("\r\n");
  });
  return [
    ...headers,
    `Content-Type: multipart/mixed; boundary="${boundary}"`,
    "",
    `--${boundary}`,
    textPart,
    ...parts.flatMap((p) => [`--${boundary}`, p]),
    `--${boundary}--`,
    "",
  ].join("\r\n");
};
export class EmailSendError extends Error {
  constructor(
    public readonly outcome: "rejected" | "unknown",
    public readonly status?: number,
  ) {
    super(
      outcome === "rejected"
        ? "Email provider rejected the send"
        : "Email send outcome requires reconciliation",
    );
  }
}
export type SendReceipt = { id: string; threadId: string; messageId: string };
export type SendOptions = {
  access: EmailAccess;
  ledger: ToolLedger<SendReceipt>;
  approve: (
    scope: EmailScope,
    message: OutgoingEmail,
    fingerprint: string,
  ) => Promise<ToolApproval>;
  fetch?: typeof fetch;
  signal?: AbortSignal;
};
export const sendGmailMessage = async (
  input: OutgoingEmail,
  options: SendOptions,
): Promise<SendReceipt> => {
  const message = structuredClone(input);
  const raw = Buffer.from(buildOutgoingMime(message)).toString("base64url");
  const owner = scope(options.access);
  ensure(owner.provider === "gmail" && options.ledger?.durable === true);
  const fingerprint = createHash("sha256")
    .update(
      toolFingerprint("email.gmail.send", {
        ...owner,
        ...{
          from: message.from,
          to: message.to,
          subject: message.subject,
          text: message.text,
          messageId: message.messageId,
          inReplyTo: message.inReplyTo ?? null,
          threadId: message.threadId ?? null,
          attachments: (message.attachments ?? []).map((a) => ({
            name: a.name,
            contentType: a.contentType,
            digest: createHash("sha256").update(a.bytes).digest("hex"),
          })),
        },
      }),
    )
    .digest("hex");
  const approve = async () => {
    const a = {
      ...(await options.approve(
        { ...owner },
        structuredClone(message),
        fingerprint,
      )),
    };
    ensure(
      a.tenant === owner.tenant &&
        a.account === owner.mailbox &&
        id(a.authorizationId) &&
        id(a.businessKey) &&
        Number.isSafeInteger(a.expiresAt) &&
        a.expiresAt > Date.now() &&
        same(owner, options.access),
    );
    options.signal?.throwIfAborted();
    return a;
  };
  const approval = await approve();
  const result = await options.ledger.execute(
    {
      approval: { ...approval },
      name: "email.gmail.send",
      fingerprint,
      ...(options.signal ? { signal: options.signal } : {}),
    },
    async () => {
      const url =
        "https://gmail.googleapis.com/gmail/v1/users/me/messages/send";
      const lease = await authorize(options.access, "gmail", "send", url);
      const live = await approve();
      ensure(
        live.businessKey === approval.businessKey &&
          live.authorizationId === approval.authorizationId &&
          live.expiresAt === approval.expiresAt &&
          lease.expiresAt > Date.now(),
      );
      const signal = AbortSignal.any([
        AbortSignal.timeout(30000),
        ...(options.signal ? [options.signal] : []),
      ]);
      try {
        signal.throwIfAborted();
        const response = await (options.fetch ?? fetch)(url, {
          method: "POST",
          redirect: "error",
          signal,
          headers: {
            authorization: "Bearer " + lease.secret,
            "content-type": "application/json",
          },
          body: JSON.stringify({
            raw,
            ...(message.threadId ? { threadId: message.threadId } : {}),
          }),
        });
        if (!response.ok) {
          void response.body?.cancel().catch(() => {});
          throw new EmailSendError(
            [400, 401, 403, 404, 413, 422, 429].includes(response.status)
              ? "rejected"
              : "unknown",
            response.status,
          );
        }
        ensure(!response.redirected);
        const result = JSON.parse(
          (await bytes(response.body, 65536, signal)).toString(),
        );
        ensure(
          id(result.id) &&
            id(result.threadId) &&
            (!message.threadId || message.threadId === result.threadId),
        );
        recordEmailSuccess("sending", { provider: "Gmail" });
        return {
          id: result.id,
          threadId: result.threadId,
          messageId: message.messageId,
        };
      } catch (error) {
        recordEmailFailure(
          "sending",
          error instanceof EmailSendError && error.status
            ? emailStatusKind(error.status)
            : "unknown",
          "Gmail delivery requires reconciliation",
          { provider: "Gmail" },
        );
        throw error instanceof EmailSendError
          ? error
          : new EmailSendError("unknown");
      }
    },
  );
  ensure(
    id(result.id) &&
      id(result.threadId) &&
      result.messageId === message.messageId,
  );
  return {
    id: result.id,
    threadId: result.threadId,
    messageId: result.messageId,
  };
};
