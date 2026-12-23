export {
  bulkSignalsFromHeaders,
  isBulkMail,
  type BulkMailSignals,
  type HeaderLike,
} from "./bulk";
export * from "./adapters/gmail";
export * from "./adapters/imap";
export * from "./adapters/microsoft";
export * from "./crypto";
export * from "./inbound";
export * from "./placement";
export * from "./stores/inMemoryStateStore";
export * from "./types";
export {
  cleanEmail,
  stripHtml,
  parseDate,
  directionFor,
  firstAddress,
} from "./utils";
export * from "./verification";
export * from "./verification-imap";
export * from "./webhooks/gmail";
export * from "./webhooks/microsoft";
export * from "./webhooks/resend";
export * from "./send";

export * from "./gmailRetry";

export type { EmailAccess, EmailScope, EmailPurpose } from "./access";
export * from "./sync";
export * from "./hooks";
