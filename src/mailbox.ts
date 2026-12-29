import { transport, type EmailAccess, ensure } from "./access";
import { observeMailboxReads } from "./healthLog";
import { readImapPage, withImapMailbox } from "./imapSession";

export type GmailEmailSyncConfig = {
  access: EmailAccess;
  userId?: string | undefined;
  query?: string | undefined;
  labelIds?: string[] | undefined;
  includeSpamTrash?: boolean | undefined;
  maxResults?: number | undefined;
  fetch?: typeof fetch | undefined;
};

export type GraphEmailSyncConfig = {
  access: EmailAccess;
  baseUrl?: string | undefined;
  userId?: string | undefined;
  folderId?: string | undefined;
  filter?: string | undefined;
  search?: string | undefined;
  top?: number | undefined;
  fetch?: typeof fetch | undefined;
};

export type IMAPEmailSyncConfig = {
  host: string;
  port?: number | undefined;
  secure?: boolean | undefined;
  username: string;
  access: EmailAccess;
  mailbox?: string | undefined;
  search?: string[] | undefined;
  maxResults?: number | undefined;
};
export type MailboxAttachment = {
  id?: string | undefined;
  name: string;
  content: string | Uint8Array;
  contentType?: string | undefined;
  encoding?: "base64" | "utf8" | undefined;
  source?: string | undefined;
  title?: string | undefined;
  metadata?: Record<string, unknown> | undefined;
};

export type MailboxMessage = {
  id: string;
  threadId?: string | undefined;
  subject?: string | undefined;
  from?: string | undefined;
  to?: string[] | undefined;
  cc?: string[] | undefined;
  sentAt?: number | string | Date | undefined;
  receivedAt?: number | string | Date | undefined;
  bodyText: string;
  bodyHtml?: string | undefined;
  metadata?: Record<string, unknown> | undefined;
  attachments?: MailboxAttachment[] | undefined;
};

export type MailboxListInput = {
  cursor?: string | undefined;
  maxResults?: number | undefined;
};

export type MailboxListResult = {
  messages: MailboxMessage[];
  nextCursor?: string | undefined;
};

export type MailboxClient = {
  listMessages: (
    input?: MailboxListInput,
  ) => Promise<MailboxListResult> | MailboxListResult;
};

type FetchLike = (
  ...args: Parameters<typeof fetch>
) => ReturnType<typeof fetch>;

async function sequential<T, R>(rows: T[], fn: (x: T) => Promise<R>) {
  ensure(Array.isArray(rows) && rows.length <= 500);
  const result: R[] = [];
  for (const row of rows) result.push(await fn(row));
  return result;
}

const stripHtml = (value: string) =>
  value
    .replace(/<style[\s\S]*?<\/style>/gi, " ")
    .replace(/<script[\s\S]*?<\/script>/gi, " ")
    .replace(/<[^>]+>/g, " ")
    .replace(/&nbsp;/gi, " ")
    .replace(/&amp;/gi, "&")
    .replace(/\s+/g, " ")
    .trim();

const decodeBase64Url = (value: string) => {
  const normalized = value.replace(/-/g, "+").replace(/_/g, "/");
  const padding =
    normalized.length % 4 === 0 ? "" : "=".repeat(4 - (normalized.length % 4));

  return Buffer.from(normalized + padding, "base64");
};

const firstHeader = (
  headers: Array<{ name?: string; value?: string }> | undefined,
  name: string,
) =>
  headers?.find((header) => header.name?.toLowerCase() === name.toLowerCase())
    ?.value;

type GmailPayload = {
  body?: { data?: string; attachmentId?: string };
  filename?: string;
  headers?: Array<{ name?: string; value?: string }>;
  mimeType?: string;
  partId?: string;
  parts?: GmailPayload[];
};

const collectGmailPayloadParts = (
  payload: GmailPayload | undefined,
): GmailPayload[] => {
  if (!payload) {
    return [];
  }

  return [
    payload,
    ...(payload.parts ?? []).flatMap((part) => collectGmailPayloadParts(part)),
  ];
};

const extractGmailBodyText = (payload: GmailPayload | undefined) => {
  const parts = collectGmailPayloadParts(payload);
  const plain = parts.find(
    (part) => part.mimeType?.toLowerCase() === "text/plain" && part.body?.data,
  );
  if (plain?.body?.data) {
    return decodeBase64Url(plain.body.data).toString("utf8");
  }

  const html = parts.find(
    (part) => part.mimeType?.toLowerCase() === "text/html" && part.body?.data,
  );
  if (html?.body?.data) {
    return stripHtml(decodeBase64Url(html.body.data).toString("utf8"));
  }

  if (payload?.body?.data) {
    return decodeBase64Url(payload.body.data).toString("utf8");
  }

  return "";
};

const toGraphAddressList = (
  value: Array<{ emailAddress?: { address?: string } }> | undefined,
) =>
  value?.map((entry) => entry.emailAddress?.address).filter(Boolean) as
    string[] | undefined;

const toGraphAttachment = (attachment: {
  id?: string;
  name?: string;
  contentType?: string;
  contentBytes?: string;
}) =>
  attachment.name && attachment.contentBytes
    ? ({
        content: attachment.contentBytes,
        contentType: attachment.contentType,
        encoding: "base64",
        id: attachment.id,
        name: attachment.name,
      } satisfies MailboxAttachment)
    : null;

const buildGraphPath = (config: GraphEmailSyncConfig) => {
  const base =
    config.userId && config.userId !== "me"
      ? `/users/${encodeURIComponent(config.userId)}`
      : "/me";

  return config.folderId
    ? `${base}/mailFolders/${encodeURIComponent(config.folderId)}/messages`
    : `${base}/messages`;
};

const parseRawEmail = (raw: string): MailboxMessage => {
  const [headerBlock, ...bodyBlocks] = raw.split(/\r?\n\r?\n/);
  const body = bodyBlocks.join("\n\n").trim();
  const lines = (headerBlock ?? "").split(/\r?\n/);
  const headers = new Map<string, string>();
  let current = "";

  for (const line of lines) {
    if (/^\s/.test(line) && current) {
      headers.set(
        current,
        `${headers.get(current) ?? ""} ${line.trim()}`.trim(),
      );
      continue;
    }

    const separator = line.indexOf(":");
    if (separator < 0) {
      continue;
    }

    current = line.slice(0, separator).trim().toLowerCase();
    headers.set(current, line.slice(separator + 1).trim());
  }

  const toList = (value: string | undefined) =>
    value
      ?.split(",")
      .map((entry) => entry.trim())
      .filter(Boolean);

  return {
    bodyText: body,
    cc: toList(headers.get("cc")),
    from: headers.get("from"),
    id:
      headers.get("message-id") ??
      headers.get("subject") ??
      crypto.randomUUID(),
    receivedAt: headers.get("date"),
    subject: headers.get("subject"),
    threadId:
      headers.get("thread-topic") ??
      headers.get("references") ??
      headers.get("subject"),
    to: toList(headers.get("to")),
  };
};

const GMAIL_MAX_RETRY_ATTEMPTS = 2;
const GMAIL_BASE_RETRY_DELAY_MS = 500;

const sleep = (ms: number) => new Promise((resolve) => setTimeout(resolve, ms));

const getRetryDelayMs = (response: Response, attempt: number) => {
  const retryAfterHeader = response.headers.get("retry-after");
  const retryAfterSeconds = retryAfterHeader
    ? Number(retryAfterHeader)
    : Number.NaN;
  if (Number.isFinite(retryAfterSeconds) && retryAfterSeconds >= 0) {
    return Math.min(10000, retryAfterSeconds * 1000);
  }

  return GMAIL_BASE_RETRY_DELAY_MS * 2 ** attempt;
};

const createGmailHttpError = (label: string, response: Response) =>
  Error(label + " failed (" + response.status + ")");
const fetchGmailWithRetry = async (
  fetchImpl: FetchLike,
  url: URL,
  init: RequestInit,
  label: string,
) => {
  for (let attempt = 0; attempt <= GMAIL_MAX_RETRY_ATTEMPTS; attempt += 1) {
    const response = await fetchImpl(url, init);
    if (response.ok) {
      return response;
    }

    if (response.status === 429 && attempt < GMAIL_MAX_RETRY_ATTEMPTS) {
      await sleep(getRetryDelayMs(response, attempt));
      continue;
    }

    throw await createGmailHttpError(label, response);
  }

  throw new Error(`${label}: retry budget exhausted`);
};

export const createGmailMailboxReader = (
  config: GmailEmailSyncConfig,
): MailboxClient =>
  observeMailboxReads("Gmail", {
    listMessages: async (
      input?: MailboxListInput,
    ): Promise<MailboxListResult> => {
      const size = input?.maxResults ?? config.maxResults ?? 100;
      ensure(Number.isSafeInteger(size) && size > 0 && size <= 500);
      const fetchImpl = transport(config.access, "gmail", config.fetch);
      const userId = config.userId ?? "me";
      const listUrl = new URL(
        `https://gmail.googleapis.com/gmail/v1/users/${encodeURIComponent(userId)}/messages`,
      );
      listUrl.searchParams.set(
        "maxResults",
        String(input?.maxResults ?? config.maxResults ?? 100),
      );
      if (input?.cursor) {
        listUrl.searchParams.set("pageToken", input.cursor);
      }
      if (config.query) {
        listUrl.searchParams.set("q", config.query);
      }
      for (const labelId of config.labelIds ?? []) {
        listUrl.searchParams.append("labelIds", labelId);
      }
      if (config.includeSpamTrash) {
        listUrl.searchParams.set("includeSpamTrash", "true");
      }

      const listResponse = await fetchGmailWithRetry(
        fetchImpl,
        listUrl,
        {
          headers: {},
        },
        "Gmail list failed",
      );

      const listJson = (await listResponse.json()) as {
        messages?: Array<{ id: string; threadId?: string }>;
        nextPageToken?: string;
      };

      ensure(
        listJson.nextPageToken === undefined ||
          (typeof listJson.nextPageToken === "string" &&
            listJson.nextPageToken.trim().length > 0 &&
            listJson.nextPageToken !== input?.cursor),
      );
      ensure(
        listJson.messages === undefined ||
          (Array.isArray(listJson.messages) &&
            listJson.messages.length <= size),
      );
      const messages = await sequential(
        listJson.messages ?? [],
        async (messageRef) => {
          ensure(typeof messageRef.id === "string" && messageRef.id.length > 0);
          const getUrl = new URL(
            `https://gmail.googleapis.com/gmail/v1/users/${encodeURIComponent(userId)}/messages/${encodeURIComponent(messageRef.id)}`,
          );
          getUrl.searchParams.set("format", "full");
          const response = await fetchGmailWithRetry(
            fetchImpl,
            getUrl,
            {
              headers: {},
            },
            `Gmail get failed for ${messageRef.id}`,
          );

          const json = (await response.json()) as {
            id: string;
            threadId?: string;
            internalDate?: string;
            labelIds?: string[];
            payload?: GmailPayload;
            snippet?: string;
          };

          ensure(json.id === messageRef.id);
          const attachments = await sequential(
            collectGmailPayloadParts(json.payload).filter(
              (part) => !!part.filename && !!part.body?.attachmentId,
            ),
            async (part) => {
              const attachmentUrl = new URL(
                `https://gmail.googleapis.com/gmail/v1/users/${encodeURIComponent(userId)}/messages/${encodeURIComponent(json.id)}/attachments/${encodeURIComponent(part.body?.attachmentId ?? "")}`,
              );
              const attachmentResponse = await fetchGmailWithRetry(
                fetchImpl,
                attachmentUrl,
                {
                  headers: {},
                },
                `Gmail attachment get failed for ${json.id}:${part.body?.attachmentId ?? "attachment"}`,
              );

              const attachmentJson = (await attachmentResponse.json()) as {
                data?: string;
              };
              if (!attachmentJson.data || !part.filename) {
                return null;
              }

              return {
                content: decodeBase64Url(attachmentJson.data).toString(
                  "base64",
                ),
                contentType: part.mimeType,
                encoding: "base64",
                id: part.body?.attachmentId,
                name: part.filename,
              } satisfies MailboxAttachment;
            },
          );

          return {
            attachments: attachments.filter(Boolean) as MailboxAttachment[],
            bodyText: extractGmailBodyText(json.payload) || json.snippet || "",
            cc: firstHeader(json.payload?.headers, "Cc")
              ?.split(",")
              .map((entry) => entry.trim())
              .filter(Boolean),
            from: firstHeader(json.payload?.headers, "From"),
            id: json.id,
            metadata: {
              gmailLabelIds: json.labelIds,
              provider: "gmail",
            },
            receivedAt: json.internalDate
              ? Number(json.internalDate)
              : undefined,
            subject: firstHeader(json.payload?.headers, "Subject"),
            threadId: json.threadId ?? messageRef.threadId,
            to: firstHeader(json.payload?.headers, "To")
              ?.split(",")
              .map((entry) => entry.trim())
              .filter(Boolean),
          } satisfies MailboxMessage;
        },
      );

      return {
        messages,
        nextCursor: listJson.nextPageToken,
      };
    },
  });

export const createGraphMailboxReader = (
  config: GraphEmailSyncConfig,
): MailboxClient =>
  observeMailboxReads("Microsoft 365", {
    listMessages: async (
      input?: MailboxListInput,
    ): Promise<MailboxListResult> => {
      const size = input?.maxResults ?? config.top ?? 100;
      ensure(Number.isSafeInteger(size) && size > 0 && size <= 500);
      const fetchImpl = transport(config.access, "microsoft", config.fetch);
      const url = new URL(
        `${config.baseUrl ?? "https://graph.microsoft.com/v1.0"}${buildGraphPath(config)}`,
      );
      url.searchParams.set(
        "$select",
        "id,conversationId,subject,from,toRecipients,ccRecipients,sentDateTime,receivedDateTime,body,hasAttachments,internetMessageId",
      );
      url.searchParams.set(
        "$top",
        String(input?.maxResults ?? config.top ?? 100),
      );
      if (config.filter) {
        url.searchParams.set("$filter", config.filter);
      }
      if (config.search) {
        url.searchParams.set("$search", config.search);
      }
      const pageUrl = input?.cursor ? new URL(input.cursor) : url;
      if (
        pageUrl.origin !== url.origin ||
        pageUrl.pathname !== url.pathname ||
        pageUrl.username ||
        pageUrl.password ||
        pageUrl.hash
      )
        throw new Error("Graph continuation does not belong to this mailbox");
      const listResponse = await fetchImpl(pageUrl, {
        redirect: "error",
        headers: {
          Prefer: 'outlook.body-content-type="text"',
        },
      });
      if (!listResponse.ok) {
        throw Error("Graph message list failed (" + listResponse.status + ")");
      }
      const listJson = (await listResponse.json()) as {
        value?: Array<Record<string, unknown>>;
        "@odata.nextLink"?: string;
      };

      ensure(Array.isArray(listJson.value) && listJson.value.length <= size);
      const continuation = listJson["@odata.nextLink"];
      if (continuation !== undefined) {
        ensure(
          typeof continuation === "string" && continuation.trim().length > 0,
        );
        const next = new URL(continuation);
        if (next.href === pageUrl.href)
          throw new Error("Graph continuation failed to advance");
        ensure(
          next.origin === url.origin &&
            next.pathname === url.pathname &&
            !next.username &&
            !next.password &&
            !next.hash,
        );
      }
      const messages = await sequential(listJson.value, async (message) => {
        ensure(typeof message.id === "string" && message.id.length > 0);
        const attachments =
          message.hasAttachments === true
            ? await (async () => {
                const attachmentsResponse = await fetchImpl(
                  `${config.baseUrl ?? "https://graph.microsoft.com/v1.0"}${buildGraphPath(config)}/${encodeURIComponent(String(message.id))}/attachments`,
                  {
                    headers: {},
                  },
                );
                if (!attachmentsResponse.ok) {
                  throw Error("Graph attachment read failed");
                }

                const attachmentsJson = (await attachmentsResponse.json()) as {
                  value?: Array<{
                    id?: string;
                    name?: string;
                    contentType?: string;
                    contentBytes?: string;
                  }>;
                };

                ensure(
                  Array.isArray(attachmentsJson.value) &&
                    !("@odata.nextLink" in attachmentsJson),
                );
                return (attachmentsJson.value ?? [])
                  .map((attachment) => toGraphAttachment(attachment))
                  .filter(Boolean) as MailboxAttachment[];
              })()
            : [];

        return {
          attachments,
          bodyText:
            typeof (message.body as { content?: unknown })?.content === "string"
              ? String((message.body as { content?: string }).content)
              : "",
          cc: toGraphAddressList(
            message.ccRecipients as Array<{
              emailAddress?: { address?: string };
            }>,
          ),
          from: (message.from as { emailAddress?: { address?: string } })
            ?.emailAddress?.address,
          id: String(message.id),
          metadata: {
            internetMessageId: message.internetMessageId,
            provider: "graph",
          },
          receivedAt: message.receivedDateTime as string | undefined,
          sentAt: message.sentDateTime as string | undefined,
          subject: message.subject as string | undefined,
          threadId: message.conversationId as string | undefined,
          to: toGraphAddressList(
            message.toRecipients as Array<{
              emailAddress?: { address?: string };
            }>,
          ),
        } satisfies MailboxMessage;
      });

      return {
        messages,
        nextCursor: listJson["@odata.nextLink"],
      };
    },
  });

export const createIMAPMailboxReader = (
  config: IMAPEmailSyncConfig,
): MailboxClient =>
  observeMailboxReads("IMAP", {
    listMessages: async (input?: MailboxListInput) => {
      ensure(
        config.secure !== false &&
          (!config.search?.length ||
            (config.search.length === 1 &&
              config.search[0]?.toUpperCase() === "ALL")),
      );
      const limit = input?.maxResults ?? config.maxResults ?? 100;
      const mailbox = config.mailbox ?? "INBOX";
      return withImapMailbox(
        { ...config, user: config.username, mailbox },
        async (client) => {
          const page = await readImapPage(
            client,
            input?.cursor,
            limit,
            true,
            false,
          );
          if (page.expired)
            throw Error("IMAP cursor expired; reviewed resync required");
          const messages = page.items.map((message) => {
            ensure(message.source);
            return {
              ...parseRawEmail(message.source.toString("utf8")),
              metadata: {
                imapMailbox: mailbox,
                imapUid: String(message.uid),
                uidValidity: page.validity,
                provider: "imap",
              },
            };
          });
          return {
            messages,
            ...(page.more ? { nextCursor: page.cursor } : {}),
          };
        },
      );
    },
  });
