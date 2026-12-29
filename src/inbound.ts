// Inbound mail — a message a receiving provider (Resend, SES, Postmark…)
// delivered to one of the host's addresses. The provider-specific webhook
// parsers in ./webhooks normalize to this shape so a host can route by
// recipient (signed reply aliases, plus-addressing) and read the human part
// of a reply without knowing which provider carried it.
import type { EmailAddress } from "./types";

export type InboundEmailMessage = {
  cc: EmailAddress[];
  /** The provider's id for the received message — the idempotency key. */
  emailId: string;
  from: EmailAddress;
  html?: string;
  /** RFC 5322 `In-Reply-To` when the provider exposes headers. */
  inReplyTo?: string;
  /** RFC 5322 `Message-ID` of the received message. */
  messageIdHeader?: string;
  provider: "resend" | (string & {});
  receivedAt?: Date;
  /** RFC 5322 `References` chain, space-separated as received. */
  references?: string;
  subject: string;
  text?: string;
  to: EmailAddress[];
};

const ADDRESS = /^[^\s@<>,;:"()]+@[^\s@<>,;:"()]+$/u;
const QUOTED_NAME = /^"((?:[^"\\]|\\.)*)"$/u;

/** A single mailbox must never implicitly select one recipient from a list. */
export const parseMailbox = (
  value: string | null | undefined,
): EmailAddress | null => {
  if (!value || /[\r\n\0]/u.test(value)) return null;
  const raw = value.trim();
  if (ADDRESS.test(raw)) return { address: raw.toLowerCase(), name: null };
  const open = raw.indexOf("<");
  if (open < 0 || !raw.endsWith(">")) return null;
  const address = raw.slice(open + 1, -1).trim();
  if (!ADDRESS.test(address)) return null;
  const label = raw.slice(0, open).trim();
  const quoted = QUOTED_NAME.exec(label);
  if (!quoted && /["@>,;:]/u.test(label)) return null;
  const name = quoted ? quoted[1]?.replace(/\\(.)/gu, "$1").trim() : label;
  return { address: address.toLowerCase(), name: name || null };
};

// Scan once, keeping commas and escaped quotes inside quoted display names.
const splitHeader = (value: string | null | undefined) => {
  if (!value || /[\r\n\0]/u.test(value)) return [];
  const parts: string[] = [];
  let quoted = false;
  let start = 0;
  for (let index = 0; index < value.length; index++) {
    const char = value[index];
    if (quoted && char === "\\") index++;
    else if (char === '"') quoted = !quoted;
    else if (!quoted && (char === "," || char === ";")) {
      parts.push(value.slice(start, index));
      start = index + 1;
    }
  }
  if (!quoted) parts.push(value.slice(start));
  return parts;
};

/** Parse header lists, including repeated To/Cc fields. */
export const parseMailboxList = (
  value: string | (string | null | undefined)[] | null | undefined,
): EmailAddress[] =>
  (Array.isArray(value) ? value : [value])
    .flatMap(splitHeader)
    .map(parseMailbox)
    .filter((entry): entry is EmailAddress => entry !== null);

// Where the human's words stop and the quoted history / signature begins.
// Each pattern is anchored to a line start; the earliest match wins.
const QUOTE_MARKERS: RegExp[] = [
  // Gmail / Apple Mail — the attribution may wrap across two lines.
  /^\s*On [\s\S]{5,300}?wrote:\s*$/mu,
  // Localized attributions.
  /^\s*Le [\s\S]{5,300}? a écrit\s*:\s*$/mu,
  /^\s*Am [\s\S]{5,300}? schrieb [\s\S]{0,120}?:\s*$/mu,
  /^\s*El [\s\S]{5,300}? escribió:\s*$/mu,
  // Quoted lines.
  /^\s*>/mu,
  // Outlook / desktop clients.
  /^\s*-{2,}\s*Original Message\s*-{2,}\s*$/imu,
  /^\s*-{2,}\s*Forwarded message\s*-{2,}\s*$/imu,
  /^\s*_{5,}\s*$/mu,
  /^\s*From:\s.+\r?\n\s*(?:Sent|Date):\s/mu,
  // Signature separator ("-- ") and the older dashes-only variant.
  /^\s*-{2,}\s*$/mu,
  // Mobile sign-offs.
  /^\s*Sent from my (?:iPhone|iPad|Android|Galaxy|BlackBerry|Windows Phone)/imu,
  /^\s*Sent from (?:Outlook|Mail|Gmail|Yahoo Mail|ProtonMail)\b/imu,
];

export type StripQuotedReplyOptions = {
  /** Hard cap on the returned text (after stripping). */
  maxLength?: number;
};

/** The sender's own words: everything before the first quoted-history or
 *  signature marker, trimmed. Returns an empty string for a reply that was
 *  nothing but quoted history. */
export const stripQuotedReply = (
  text: string | null | undefined,
  options: StripQuotedReplyOptions = {},
) => {
  const source = (text ?? "").replace(/\r\n/gu, "\n");
  let cut = source.length;
  for (const marker of QUOTE_MARKERS) {
    const index = source.search(marker);
    if (index >= 0 && index < cut) cut = index;
  }
  const stripped = source.slice(0, cut).trim();

  return options.maxLength === undefined
    ? stripped
    : stripped.slice(0, options.maxLength);
};

/** A one-line preview of a reply for notifications and list rows. */
export const replyPreview = (text: string, maxLength = 140) => {
  const collapsed = text.replace(/\s+/gu, " ").trim();
  if (collapsed.length <= maxLength) return collapsed;

  return `${collapsed.slice(0, Math.max(0, maxLength - 1)).trimEnd()}…`;
};
