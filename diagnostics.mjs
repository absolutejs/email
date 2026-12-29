// Static checks only. Never evaluate caller expressions or report option values.
const targets = [
  {
    name: "createMicrosoftVerificationMessageLookup",
    from: "@absolutejs/email/verification",
  },
  {
    name: "createMicrosoftVerificationMessageLookup",
    from: "@absolutejs/email",
  },
  {
    name: "createGmailVerificationMessageLookup",
    from: "@absolutejs/email/verification",
  },
  { name: "createGmailVerificationMessageLookup", from: "@absolutejs/email" },
  { name: "createEmailHealthChecks", from: "@absolutejs/email/health" },
  { name: "fetchImapMessages", from: "@absolutejs/email" },
  { name: "ingestEmailWebhook", from: "@absolutejs/email" },
  { name: "buildOutgoingMime", from: "@absolutejs/email" },
  { name: "sendGmailMessage", from: "@absolutejs/email" },
  { name: "syncEmailPage", from: "@absolutejs/email" },
  {
    name: "createGmailMailboxReader",
    methods: ["listMessages"],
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
    methods: ["listMessages"],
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
    methods: ["listMessages"],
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
    methods: ["getMessage", "watch", "searchMessages", "listHistory"],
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
    methods: [
      "getMessage",
      "listDelta",
      "searchMessages",
      "createOrRenewSubscription",
    ],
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
    methods: ["inspect", "commit", "reset"],
    from: "@absolutejs/email",
    fields: { authorize: "function", accept: "function" },
  },
];
function inspectEmail(review, { absent, unknown }) {
  const { call, errors, pending } = review;
  const { name, method } = call;
  const { get, warnings, prod } = review;
  const arg = (i, k) => call.argumentLiteral(i, k);
  const id = (v) =>
    typeof v === "string" &&
    !!v.trim() &&
    v.length <= 512 &&
    !/[\x00-\x1f\x7f]/.test(v);
  function check(k, v, valid, hint, optional = false) {
    if (v === unknown) pending.add(k);
    else if (!(optional && v === absent) && !valid(v))
      errors.add(k + " " + hint);
  }
  function count(k, max, v = get(k)) {
    check(
      k,
      v,
      (x) => Number.isSafeInteger(x) && x > 0 && x <= max,
      "must be an integer from 1 to " + max,
      true,
    );
  }
  function field(i, k, valid = id, hint = "is required") {
    check(k, arg(i, k), valid, hint);
  }
  function callback(i, k) {
    if (i === 0) review.callback(k);
    else
      check(
        k,
        call.argumentField(i, k)?.callback,
        (v) => v === true,
        "requires a callback",
      );
  }
  function scope(i, prefix, provider, lease = false) {
    for (const key of ["tenant", "mailbox"]) field(i, prefix + key);
    field(
      i,
      prefix + "provider",
      (v) =>
        provider
          ? provider === v
          : ["gmail", "microsoft", "imap", "resend"].includes(v),
      "must match the email provider",
    );
    if (lease) {
      callback(i, prefix + "lease");
      callback(i, prefix + "authorize");
    }
  }
  function graphUrl(v) {
    try {
      const u = new URL(v);
      return (
        u.origin === "https://graph.microsoft.com" &&
        !u.username &&
        !u.password &&
        !u.hash
      );
    } catch {
      return false;
    }
  }
  function imap(prefix, user) {
    for (const k of ["host", user]) field(0, prefix + k);
    if (user === "user") field(0, prefix + "accountEmail");
    count(prefix + "port", 65535);
    check(
      prefix + "secure",
      get(prefix + "secure"),
      (v) => v === true,
      "requires TLS",
      true,
    );
    check(
      prefix + "mailbox",
      get(prefix + "mailbox"),
      id,
      "requires a mailbox name",
      true,
    );
    scope(0, prefix + "access.", "imap", true);
  }
  function durable() {
    field(1, "ledger.durable", (v) => v === true, "must be true");
    callback(1, "ledger.execute");
  }
  const address = (v) =>
    typeof v === "string" &&
    v.length <= 254 &&
    /^[a-zA-Z0-9.!#$%&'*+/=?^_`{|}~-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$/.test(v);
  const messageId = (v) =>
    typeof v === "string" &&
    v.length <= 254 &&
    /^<[a-zA-Z0-9._-]+@[a-zA-Z0-9.-]+>$/.test(v);
  if (method === "listMessages") {
    count("maxResults", 500);
    const cursor = get("cursor");
    if (cursor !== absent) {
      if (name === "createGraphMailboxReader")
        check("cursor", cursor, graphUrl, "must stay on Graph");
      else if (name === "createIMAPMailboxReader")
        check(
          "cursor",
          cursor,
          (v) => typeof v === "string" && /^\d+:\d+$/.test(v),
          "requires validity and UID",
        );
      else review.text("cursor");
    }
    return;
  }
  if (method === "getMessage" || method === "watch") {
    review.text("$self");
    return;
  }
  if (method === "listHistory") {
    count("maxPages", 100);
    const v = get("cursor");
    if (v === absent || v === null)
      warnings.add("A missing Gmail cursor requires reviewed resync");
    else
      check(
        "cursor",
        v,
        (x) => typeof x === "string" && /^\d{1,32}$/.test(x),
        "must be a Gmail history ID",
      );
    return;
  }
  if (method === "searchMessages") {
    review.text("query");
    count("maxResults", name === "createGmailClient" ? 500 : 100);
    if (name === "createGmailClient") count("maxPages", 100);
    return;
  }
  if (method === "listDelta") {
    count("pageSize", 100);
    check(
      "folderId",
      get("folderId"),
      (v) => id(v) && v !== "." && v !== "..",
      "must identify a folder",
      true,
    );
    if (get("cursor") !== null)
      check(
        "cursor",
        get("cursor"),
        (v) => graphUrl(v) && !!new URL(v).search,
        "requires a Graph continuation",
        true,
      );
    return;
  }
  if (method === "createOrRenewSubscription") {
    review.text("clientState");
    review.text("notificationUrl");
    review.endpoint("notificationUrl");
    if (
      typeof get("notificationUrl") === "string" &&
      !get("notificationUrl").startsWith("https://")
    )
      errors.add("Use HTTPS for notificationUrl");
    if (get("rich") !== absent && review.object("rich")) {
      review.text("rich.encryptionCertificate");
      review.text("rich.encryptionCertificateId");
    }
    if (prod && typeof get("clientState") === "string")
      warnings.add("Load clientState privately");
    return;
  }
  if (name === "createPostgresEmailPageStore" || name === "syncEmailPage") {
    if (method || name === "syncEmailPage") {
      scope(0, "");
      field(0, "stream");
      if (!method) {
        field(1, "durable", (v) => v === true, "requires a durable page store");
        callback(1, "inspect");
        callback(1, "commit");
        check(
          "read",
          call.argumentCallback(2),
          (v) => v === true,
          "must be a callback",
        );
      } else if (method !== "inspect") {
        check(
          "revision",
          arg(1),
          (v) => Number.isSafeInteger(v) && v >= 0,
          "must be a nonnegative safe integer",
        );
        if (method === "reset") {
          for (const k of ["actor", "reason", "evidence"]) field(2, k);
          if (arg(2, "baseline") !== null)
            field(
              2,
              "baseline",
              (v) => typeof v === "string" && !!v.trim() && v.length <= 16384,
            );
        } else {
          const messages = call.argumentMembers(2, "messages", "list");
          if (!messages) {
            if (arg(2, "messages") === unknown) pending.add("messages");
            else errors.add("Supply a messages list");
          }
          const expired = arg(2, "expired");
          if (expired === unknown) pending.add("expired");
          else if (expired === true) {
            if (messages?.length)
              errors.add("An expired page must contain no messages");
          } else
            field(
              2,
              "cursor",
              (v) =>
                typeof v === "string" &&
                !!v.trim() &&
                v.length <= 16384 &&
                !v.includes("\0"),
            );
        }
      }
      return;
    }
    review.methods("runner", "transaction");
    review.methods("codec", "seal", "open");
    review.callback("authorize");
    review.callback("accept");
  } else if (
    name === "createGmailClient" ||
    name === "createMicrosoftGraphEmailClient"
  ) {
    scope(0, "", name === "createGmailClient" ? "gmail" : "microsoft", true);
    check(
      "fetch",
      call.argumentCallback(1),
      (v) => v === true,
      "requires a callback",
      true,
    );
  } else if (name.endsWith("MailboxReader")) {
    if (name === "createIMAPMailboxReader") imap("", "username");
    else {
      const graph = name === "createGraphMailboxReader";
      scope(0, "access.", graph ? "microsoft" : "gmail", true);
      review.callback("fetch", true);
      review.optionalText("userId");
      if (graph) {
        check(
          "baseUrl",
          get("baseUrl"),
          graphUrl,
          "must use the Microsoft Graph origin",
          true,
        );
        review.optionalText("folderId");
      }
    }
    count(name === "createGraphMailboxReader" ? "top" : "maxResults", 500);
  } else if (name === "fetchImapMessages") {
    imap("", "user");
    count("limit", 500, arg(1, "limit"));
    return;
  } else if (name.endsWith("VerificationMessageLookup")) {
    count("maxCandidates", 100);
    if (name === "createImapVerificationMessageLookup") imap("config.", "user");
    else {
      review.text("accountEmail");
      review.methods("client", "searchMessages", "getMessage");
    }
  } else if (name === "ingestEmailWebhook") {
    scope(1, "owner.");
    durable();
    callback(1, "authorize");
    callback(1, "handle");
    const provider = arg(1, "binding.provider"),
      owner = arg(1, "owner.provider");
    if (provider === unknown) pending.add("binding.provider");
    else if (
      !["gmail", "microsoft", "resend"].includes(provider) ||
      (owner !== unknown && owner !== provider)
    )
      errors.add("Match webhook binding to the owner provider");
    else if (provider === "resend") {
      field(1, "binding.recipient");
      field(1, "binding.secret");
    } else {
      callback(1, "binding.keys");
      for (const k of [
        "audience",
        "subscription",
        ...(provider === "gmail"
          ? ["serviceAccount", "accountEmail"]
          : ["directoryId", "clientState"]),
      ])
        field(1, "binding." + k);
    }
    if (
      prod &&
      ["binding.secret", "binding.clientState"].some(
        (k) => typeof arg(1, k) === "string",
      )
    )
      warnings.add("Load webhook credentials privately");
    return;
  } else if (name === "sendGmailMessage" || name === "buildOutgoingMime") {
    field(0, "from", address, "must be one mailbox address");
    field(0, "messageId", messageId, "must be a bracketed email message ID");
    check(
      "inReplyTo",
      get("inReplyTo"),
      messageId,
      "requires a bracketed parent ID",
      true,
    );
    if (get("threadId") === unknown) pending.add("threadId");
    else if (get("threadId") !== absent) {
      field(
        0,
        "threadId",
        (v) => typeof v === "string" && /^[a-zA-Z0-9_-]{1,200}$/.test(v),
      );
      field(0, "inReplyTo", messageId);
    }
    field(
      0,
      "subject",
      (v) => id(v) && v.length <= 300,
      "must be a single nonblank header up to 300 characters",
    );
    field(
      0,
      "text",
      (v) =>
        typeof v === "string" &&
        !!v.trim() &&
        new TextEncoder().encode(v).length <= 100000,
      "must be nonblank and at most 100000 bytes",
    );
    const to = call.members("to", "list");
    if (!to && get("to") === unknown) pending.add("to");
    else if (!to?.length || to.length > 20)
      errors.add("Supply 1 to 20 recipients");
    else
      for (const item of to)
        check("to", item.literal("$self"), address, "requires valid addresses");
    if (get("attachments") !== absent) {
      const items = call.members("attachments", "list");
      if (!items && get("attachments") === unknown) pending.add("attachments");
      else if (!items || items.length > 5)
        errors.add("Supply at most five attachments");
      else
        for (const item of items) {
          check(
            "attachment name",
            item.literal("name"),
            (v) => id(v) && v.length <= 200,
            "must be a safe filename",
          );
          check(
            "contentType",
            item.literal("contentType"),
            (v) =>
              typeof v === "string" &&
              /^[a-zA-Z0-9.+-]+\/[a-zA-Z0-9.+-]+$/.test(v),
            "requires a MIME type",
          );
          if (item.literal("bytes") !== unknown)
            errors.add("Supply attachment bytes");
          else pending.add("attachment bytes and total size");
        }
    }
    if (name === "sendGmailMessage") {
      scope(1, "access.", "gmail", true);
      durable();
      callback(1, "approve");
    }
    return;
  } else if (name === "createEmailHealthChecks") {
    review.limit("windowMs");
    review.limit("graceMs", 0);
    review.limit("failAfter");
    review.callback("now", true);
    const exclude = call.members("exclude", "list");
    if (exclude)
      for (const item of exclude)
        check(
          "exclude",
          item.literal("$self"),
          (v) =>
            [
              "email_sending",
              "email_mailbox_reads",
              "email_push_subscriptions",
              "email_inbound_webhooks",
            ].includes(v),
          "contains an unknown check",
        );
    else if (get("exclude") === unknown) pending.add("exclude");
    else if (get("exclude") !== absent) errors.add("Supply an exclude list");
    return;
  }
  const target = targets.find(
    (entry) => entry.name === call.name && entry.from === call.from,
  );
  for (const [key, kind] of Object.entries(target.fields ?? {})) {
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
