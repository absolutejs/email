// Static checks only. Never evaluate caller expressions or report option values.
const targets = [
  {
    name: "createGmailMailboxReader",
    from: "@absolutejs/email/mailbox",
    fields: {
      userId: "string",
      query: "string",
      includeSpamTrash: "boolean",
      maxResults: "number",
    },
  },
  {
    name: "createGraphMailboxReader",
    from: "@absolutejs/email/mailbox",
    fields: {
      baseUrl: "string",
      userId: "string",
      folderId: "string",
      filter: "string",
      search: "string",
      top: "number",
    },
  },
  {
    name: "createIMAPMailboxReader",
    from: "@absolutejs/email/mailbox",
    fields: {
      host: "string",
      port: "number",
      secure: "boolean",
      username: "string",
      mailbox: "string",
      maxResults: "number",
    },
  },
  {
    name: "createImapVerificationMessageLookup",
    from: "@absolutejs/email/verification/imap",
    fields: { fetch: "function", maxCandidates: "number" },
  },
  {
    name: "createGmailClient",
    from: "@absolutejs/email",
    fields: {
      tenant: "string",
      mailbox: "string",
      provider: ["gmail", "microsoft", "imap", "resend"],
      lease: "function",
      authorize: "function",
    },
  },
  {
    name: "createImapVerificationMessageLookup",
    from: "@absolutejs/email",
    fields: { fetch: "function", maxCandidates: "number" },
  },
  {
    name: "createMicrosoftGraphEmailClient",
    from: "@absolutejs/email",
    fields: {
      tenant: "string",
      mailbox: "string",
      provider: ["gmail", "microsoft", "imap", "resend"],
      lease: "function",
      authorize: "function",
    },
  },
  {
    name: "createPostgresEmailPageStore",
    from: "@absolutejs/email",
    fields: { authorize: "function", accept: "function" },
  },
];
function inspectEmail(review, { absent, unknown }) {
  const { call, errors, pending } = review;
  const target = targets.find(
    (entry) => entry.name === call.name && entry.from === call.from,
  );
  for (const [key, kind] of Object.entries(target.fields)) {
    const field = call.argumentField?.(0, key);
    if (!field || field.literal === absent) {
      continue;
    }
    const { literal: value, callback } = field;
    if (value === unknown && callback === unknown) {
      pending.add(key);
      continue;
    }
    const valid = Array.isArray(kind)
      ? kind.includes(value)
      : kind === "function"
        ? callback === true
        : typeof value === kind;
    if (!valid) {
      errors.add(
        "Set " +
          key +
          " to " +
          (Array.isArray(kind) ? "one of " + kind.join(", ") : "a " + kind),
      );
      continue;
    }
    if (["host"].includes(key) && !(value.trim().length > 0))
      errors.add("Use nonblank text for " + key);
    if (
      ["maxResults", "maxCandidates", "top"].includes(key) &&
      !(Number.isSafeInteger(value) && value > 0)
    )
      errors.add("Use a positive integer for " + key);
    if (
      ["port"].includes(key) &&
      !(Number.isInteger(value) && value >= 1 && value <= 65535)
    )
      errors.add("Use a TCP port from 1 to 65535 for " + key);
  }
}
export default {
  contract: 1,
  check(context) {
    if (!context.reviewSource)
      return [
        {
          id: "source",
          label: "email diagnostics",
          status: "skip",
          detail: "Use Doctor 0.147.0 or later for package source checks.",
        },
      ];
    return context.reviewSource(targets, inspectEmail);
  },
};
