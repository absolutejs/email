import type {
  EmailDeltaResult,
  EmailFetch,
  EmailSubscriptionResult,
  NormalizedEmailMessage,
  TokenCredential,
} from "../types";
import {
  cleanEmail,
  directionFor,
  fetchJson,
  firstAddress,
  parseDate,
  stripHtml,
} from "../utils";
import {
  emailStatusKind,
  recordEmailFailure,
  recordEmailSubscription,
  recordEmailSuccess,
} from "../healthLog";

const GMAIL_API = "https://gmail.googleapis.com/gmail/v1/users/me";
const MAX_HISTORY_PAGES = 5;
const MAX_WATCH_LEASE_MS = 6 * 24 * 60 * 60 * 1000;

export type GmailHeader = {
  name?: string;
  value?: string;
};

export type GmailMessagePart = {
  body?: {
    data?: string;
  };
  mimeType?: string;
  parts?: GmailMessagePart[];
};

export type GmailMessage = {
  historyId?: string;
  id?: string;
  internalDate?: string;
  labelIds?: string[];
  payload?: GmailMessagePart & {
    headers?: GmailHeader[];
  };
  snippet?: string;
  threadId?: string;
};

export type GmailHistoryResponse = {
  history?: {
    messages?: { id?: string; threadId?: string }[];
    messagesAdded?: { message?: { id?: string; threadId?: string } }[];
  }[];
  historyId?: string;
  nextPageToken?: string;
};

export type GmailMessageListResponse = {
  messages?: { id?: string; threadId?: string }[];
  nextPageToken?: string;
  resultSizeEstimate?: number;
};

export type GmailWatchResponse = {
  expiration?: string;
  historyId?: string;
};

export type GmailClient = {
  getMessage: (id: string) => Promise<GmailMessage | null>;
  listHistory: (input: {
    cursor?: string | null;
    maxPages?: number;
  }) => Promise<EmailDeltaResult<{ id: string; threadId?: string }>>;
  searchMessages: (input: {
    maxResults?: number;
    query: string;
    /** Opt into complete bounded pagination; throws if the search is incomplete. */
    maxPages?: number;
  }) => Promise<{ id: string; threadId?: string }[]>;
  watch: (topicName: string) => Promise<
    EmailSubscriptionResult & {
      cursor?: string | null;
    }
  >;
};

const decodeBase64Url = (value: string) =>
  Buffer.from(value.replace(/-/gu, "+").replace(/_/gu, "/"), "base64").toString(
    "utf8",
  );

const header = (message: GmailMessage, name: string) =>
  message.payload?.headers?.find(
    (item) => item.name?.toLowerCase() === name.toLowerCase(),
  )?.value ?? null;

const headerValues = (message: GmailMessage, name: string) =>
  (message.payload?.headers ?? []).flatMap((item) =>
    item.name?.toLowerCase() === name.toLowerCase() && item.value !== undefined
      ? [item.value]
      : [],
  );

const collectPartText = (part: GmailMessagePart | undefined): string | null => {
  if (!part) return null;
  if (part.mimeType === "text/plain" && part.body?.data) {
    return decodeBase64Url(part.body.data);
  }
  if (part.mimeType === "text/html" && part.body?.data) {
    return stripHtml(decodeBase64Url(part.body.data), true);
  }
  const nested = part.parts
    ?.map((child) => collectPartText(child))
    .find((value) => value && value.length > 0);

  return nested ?? null;
};

const parseAddress = (value: string | null | undefined) => {
  const raw = value ?? "";
  const bracket = raw.match(/^(.*)<([^>]+)>$/u);
  if (!bracket) return { address: cleanEmail(raw), name: null };

  return {
    address: cleanEmail(bracket[2]),
    name: bracket[1]?.replace(/^"|"$/gu, "").trim() || null,
  };
};

const parseAddressList = (value: string | null | undefined) =>
  (value ?? "")
    .split(",")
    .map(parseAddress)
    .filter((item) => item.address);

export const createGmailClient = (
  credential: TokenCredential,
  fetcher: EmailFetch = fetch,
): GmailClient => ({
  getMessage: async (id) => {
    const response = await fetchJson<GmailMessage>(
      `${GMAIL_API}/messages/${encodeURIComponent(id)}?format=full`,
      credential,
      undefined,
      fetcher,
    );

    if (response.status === 404) return null;
    if (!response.ok || !response.body)
      throw new Error(`Gmail message read failed (${response.status})`);
    return response.body;
  },
  listHistory: async ({ cursor, maxPages = MAX_HISTORY_PAGES }) => {
    if (!Number.isInteger(maxPages) || maxPages < 1 || maxPages > 100)
      throw new TypeError("maxPages must be between 1 and 100");
    if (!cursor) return { cursor: null, expired: true, messages: [] };
    const byId = new Map<string, { id: string; threadId?: string }>();
    if (!/^\d{1,32}$/.test(cursor))
      return { cursor, expired: true, messages: [] };
    let latestCursor = cursor;
    let pageToken: string | undefined;

    for (let page = 0; page < maxPages; page += 1) {
      const params = new URLSearchParams({
        historyTypes: "messageAdded",
        startHistoryId: cursor,
      });
      if (pageToken) params.set("pageToken", pageToken);
      const response = await fetchJson<GmailHistoryResponse>(
        `${GMAIL_API}/history?${params.toString()}`,
        credential,
        undefined,
        fetcher,
      );
      if (response.status === 404) {
        return { cursor, expired: true, messages: [] };
      }
      if (!response.ok || !response.body) {
        throw new Error(`Gmail history read failed (${response.status})`);
      }
      for (const entry of response.body.history ?? []) {
        for (const added of entry.messagesAdded ?? []) {
          const id = added.message?.id;
          if (!id) throw Error("Incomplete Gmail history");
          if (id) {
            byId.set(
              id,
              added.message?.threadId
                ? { id, threadId: added.message.threadId }
                : { id },
            );
          }
        }
        for (const message of entry.messages ?? []) {
          if (!message.id) throw Error("Incomplete Gmail history");
          if (message.id) {
            byId.set(
              message.id,
              message.threadId
                ? { id: message.id, threadId: message.threadId }
                : { id: message.id },
            );
          }
        }
      }
      if (!response.body.historyId || !/^\d+$/.test(response.body.historyId))
        throw new Error("Gmail history response is missing a valid cursor");
      if (BigInt(response.body.historyId) < BigInt(cursor) || byId.size > 10000)
        throw Error("Invalid Gmail history page");
      latestCursor = response.body.historyId;
      pageToken = response.body.nextPageToken;
      if (!pageToken) break;
    }

    if (pageToken)
      throw new Error(
        "Gmail history is incomplete; preserve the previous cursor and retry with a larger page budget",
      );
    return {
      cursor: latestCursor,
      expired: false,
      messages: [...byId.values()],
    };
  },
  searchMessages: async ({ maxResults = 10, query, maxPages }) => {
    if (!Number.isInteger(maxResults) || maxResults < 1 || maxResults > 500)
      throw new Error("Gmail maxResults must be between 1 and 500");
    if (
      maxPages !== undefined &&
      (!Number.isInteger(maxPages) || maxPages < 1 || maxPages > 100)
    )
      throw new Error("Gmail maxPages must be between 1 and 100");
    const byId = new Map<string, { id: string; threadId?: string }>();
    let pageToken: string | undefined;
    for (let page = 0; page < (maxPages ?? 1); page++) {
      const params = new URLSearchParams({
        includeSpamTrash: "true",
        maxResults: String(maxResults),
        q: query,
      });
      if (pageToken) params.set("pageToken", pageToken);
      const response = await fetchJson<GmailMessageListResponse>(
        `${GMAIL_API}/messages?${params.toString()}`,
        credential,
        undefined,
        fetcher,
      );
      if (!response.ok || !response.body)
        throw new Error(`Gmail search failed (${response.status})`);
      for (const message of response.body.messages ?? []) {
        if (!message.id) continue;
        byId.set(
          message.id,
          message.threadId
            ? { id: message.id, threadId: message.threadId }
            : { id: message.id },
        );
      }
      pageToken = response.body.nextPageToken;
      if (!pageToken) break;
    }
    if (pageToken && maxPages !== undefined)
      throw new Error(
        "Gmail search is incomplete; retry with a larger page budget or narrower query",
      );
    return [...byId.values()];
  },
  watch: async (topicName) => {
    const response = await fetchJson<GmailWatchResponse>(
      `${GMAIL_API}/watch`,
      credential,
      {
        body: JSON.stringify({
          labelIds: ["INBOX", "SENT"],
          topicName,
        }),
        method: "POST",
      },
      fetcher,
    );
    if (!response.ok || !response.body) {
      recordEmailFailure(
        "subscriptions",
        emailStatusKind(response.status),
        `Gmail watch failed (${response.status})`,
        { provider: "Gmail" },
      );
      throw new Error(`Gmail watch failed (${response.status})`);
    }
    const expiration = response.body.expiration
      ? new Date(Number(response.body.expiration))
      : new Date(Date.now() + MAX_WATCH_LEASE_MS);
    recordEmailSuccess("subscriptions", { provider: "Gmail" });
    recordEmailSubscription("Gmail", topicName, expiration.getTime());

    return {
      cursor: response.body.historyId ?? null,
      expiration,
      id: topicName,
    };
  },
});

export const gmailMessageToNormalized = (
  message: GmailMessage,
  input: { accountEmail: string },
): NormalizedEmailMessage | null => {
  if (!message.id) return null;
  const from = parseAddress(header(message, "from"));
  const to = parseAddressList(header(message, "to"));
  const bodyText = collectPartText(message.payload);

  return {
    accountEmail: cleanEmail(input.accountEmail),
    authenticationResults: headerValues(message, "authentication-results"),
    bodyText,
    cc: parseAddressList(header(message, "cc")),
    direction: directionFor(input.accountEmail, from.address),
    from: from.address ? from : null,
    id: message.id,
    occurredAt: parseDate(message.internalDate),
    provider: "gmail",
    raw: message,
    snippet: message.snippet ?? null,
    subject: header(message, "subject"),
    threadId: message.threadId ?? null,
    to,
  };
};

export const gmailMessagesToNormalized = async (
  client: GmailClient,
  messages: { id: string }[],
  input: { accountEmail: string },
) => {
  const normalized: NormalizedEmailMessage[] = [];
  for (const item of messages) {
    const full = await client.getMessage(item.id);
    const row = full ? gmailMessageToNormalized(full, input) : null;
    if (row) normalized.push(row);
  }

  return normalized;
};

export const gmailCounterpartEmail = (message: NormalizedEmailMessage) =>
  message.direction === "outbound"
    ? firstAddress(message.to)
    : cleanEmail(message.from?.address);
