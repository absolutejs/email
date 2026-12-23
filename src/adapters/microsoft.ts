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
  parseDate,
  stripHtml,
} from "../utils";
import {
  emailStatusKind,
  recordEmailFailure,
  recordEmailSubscription,
  recordEmailSuccess,
} from "../healthLog";

const GRAPH_BASE = "https://graph.microsoft.com/v1.0";
const DEFAULT_PAGE_SIZE = 100;

export type MicrosoftGraphRecipient = {
  emailAddress?: {
    address?: string;
    name?: string;
  };
};

export type MicrosoftGraphMessage = {
  body?: { content?: string; contentType?: string };
  bodyPreview?: string | null;
  ccRecipients?: MicrosoftGraphRecipient[];
  conversationId?: string;
  from?: MicrosoftGraphRecipient;
  id?: string;
  internetMessageId?: string;
  internetMessageHeaders?: { name?: string; value?: string }[];
  receivedDateTime?: string;
  sentDateTime?: string;
  subject?: string | null;
  toRecipients?: MicrosoftGraphRecipient[];
};

export type MicrosoftGraphMessagePage = {
  "@odata.deltaLink"?: string;
  "@odata.nextLink"?: string;
  value?: MicrosoftGraphMessage[];
};

export type MicrosoftGraphSubscription = {
  clientState?: string;
  expirationDateTime?: string;
  id?: string;
};

export type MicrosoftEmailClient = {
  createOrRenewSubscription: (input: {
    changeType?: string;
    clientState: string;
    rich?: { encryptionCertificate: string; encryptionCertificateId: string };
    expiration: Date;
    notificationUrl: string;
    resource?: string;
    subscriptionId?: string | null;
  }) => Promise<EmailSubscriptionResult>;
  getMessage: (id: string) => Promise<MicrosoftGraphMessage | null>;
  listDelta: (input?: {
    cursor?: string | null;
    pageSize?: number;
    folderId?: string;
  }) => Promise<EmailDeltaResult<MicrosoftGraphMessage>>;
  searchMessages: (input: {
    maxResults?: number;
    query: string;
  }) => Promise<MicrosoftGraphMessage[]>;
};

const isPage = (value: unknown): value is MicrosoftGraphMessagePage =>
  typeof value === "object" && value !== null;

const isSubscription = (value: unknown): value is MicrosoftGraphSubscription =>
  typeof value === "object" && value !== null;

const deltaUrl = (pageSize: number, folder: string) => {
  const params = new URLSearchParams({
    $select:
      "id,internetMessageId,conversationId,subject,bodyPreview,body,from,toRecipients,ccRecipients,receivedDateTime,sentDateTime",
    $top: String(pageSize),
  });

  return `${GRAPH_BASE}/me/mailFolders/${encodeURIComponent(folder)}/messages/delta?${params.toString()}`;
};

const searchUrl = (query: string, maxResults: number) => {
  const params = new URLSearchParams({
    $search: `"${query.replace(/["\\]/gu, " ").trim()}"`,
    $select:
      "id,internetMessageId,conversationId,subject,bodyPreview,body,from,toRecipients,ccRecipients,receivedDateTime,sentDateTime",
    $top: String(maxResults),
  });

  return `${GRAPH_BASE}/me/messages?${params.toString()}`;
};

const messageUrl = (id: string) => {
  const params = new URLSearchParams({
    $select:
      "id,internetMessageId,internetMessageHeaders,conversationId,subject,bodyPreview,body,from,toRecipients,ccRecipients,receivedDateTime,sentDateTime",
  });
  return `${GRAPH_BASE}/me/messages/${encodeURIComponent(id)}?${params.toString()}`;
};

const graphEmail = (recipient: MicrosoftGraphRecipient | undefined) =>
  cleanEmail(recipient?.emailAddress?.address);

const graphName = (recipient: MicrosoftGraphRecipient | undefined) =>
  recipient?.emailAddress?.name?.trim() || null;

export const createMicrosoftGraphEmailClient = (
  credential: TokenCredential,
  fetcher: EmailFetch = fetch,
): MicrosoftEmailClient => ({
  createOrRenewSubscription: async (input) => {
    if (
      !input.clientState?.trim() ||
      !input.notificationUrl?.startsWith("https://")
    )
      throw Error("Invalid Graph subscription");
    if (
      input.rich &&
      (!input.rich.encryptionCertificate || !input.rich.encryptionCertificateId)
    )
      throw Error("Missing Graph certificate");
    const response = await fetchJson<MicrosoftGraphSubscription>(
      input.subscriptionId
        ? `${GRAPH_BASE}/subscriptions/${input.subscriptionId}`
        : `${GRAPH_BASE}/subscriptions`,
      credential,
      {
        body: JSON.stringify({
          ...(input.rich && !input.subscriptionId
            ? {
                includeResourceData: true,
                encryptionCertificate: input.rich.encryptionCertificate,
                encryptionCertificateId: input.rich.encryptionCertificateId,
              }
            : {}),
          changeType: input.changeType ?? "created,updated",
          clientState: input.clientState,
          expirationDateTime: input.expiration.toISOString(),
          notificationUrl: input.notificationUrl,
          resource: input.resource ?? "me/messages",
        }),
        method: input.subscriptionId ? "PATCH" : "POST",
      },
      fetcher,
    );
    const provider = { provider: "Microsoft 365" };
    if (!response.ok || !isSubscription(response.body)) {
      recordEmailFailure(
        "subscriptions",
        emailStatusKind(response.status),
        `Graph subscription ${input.subscriptionId ? "renewal" : "creation"} failed (${response.status})`,
        provider,
      );
      return { expiration: null, id: input.subscriptionId ?? null };
    }
    const expiration = response.body.expirationDateTime
      ? new Date(response.body.expirationDateTime)
      : input.expiration;
    const id = response.body.id ?? input.subscriptionId ?? null;
    recordEmailSuccess("subscriptions", provider);
    if (id) recordEmailSubscription("Microsoft 365", id, expiration.getTime());

    return { expiration, id };
  },
  getMessage: async (id) => {
    const response = await fetchJson<MicrosoftGraphMessage>(
      messageUrl(id),
      credential,
      {
        headers: { Prefer: 'outlook.body-content-type="text"' },
      },
      fetcher,
    );
    if (response.status === 404) return null;
    if (!response.ok || !response.body?.id)
      throw Error("Microsoft Graph read failed (" + response.status + ")");
    return response.body;
  },
  listDelta: async (input = {}) => {
    const folder = input.folderId ?? "inbox",
      size = input.pageSize ?? DEFAULT_PAGE_SIZE;
    if (
      !folder ||
      folder === "." ||
      folder === ".." ||
      !Number.isSafeInteger(size) ||
      size < 1 ||
      size > 100
    )
      throw Error("Invalid Graph folder or page size");
    const initial = deltaUrl(size, folder);
    function valid(value: string) {
      try {
        const u = new URL(value);
        return (
          typeof value === "string" &&
          value.length <= 16384 &&
          u.origin === "https://graph.microsoft.com" &&
          !u.username &&
          !u.password &&
          !u.hash &&
          u.pathname === new URL(initial).pathname &&
          !!u.search
        );
      } catch {
        return false;
      }
    }
    if (input.cursor != null && !valid(input.cursor))
      return { cursor: input.cursor, expired: true, messages: [] };
    const response = await fetchJson<MicrosoftGraphMessagePage>(
      input.cursor ?? initial,
      credential,
      undefined,
      fetcher,
    );
    if (response.status === 410)
      return { cursor: input.cursor ?? null, expired: true, messages: [] };
    const body = response.body,
      delta = body?.["@odata.deltaLink"],
      next = body?.["@odata.nextLink"],
      cursor = delta ?? next;
    if (
      !response.ok ||
      !cursor ||
      !valid(cursor) ||
      !!delta === !!next ||
      !Array.isArray(body?.value) ||
      body.value.length > 1000 ||
      body.value.some((m) => !m?.id) ||
      (input.cursor === cursor && (next || body.value.length))
    )
      throw Error("Microsoft Graph delta failed (" + response.status + ")");
    return { cursor, messages: body.value };
  },
  searchMessages: async ({ maxResults = 20, query }) => {
    const response = await fetchJson<MicrosoftGraphMessagePage>(
      searchUrl(query, Math.max(1, Math.min(100, maxResults))),
      credential,
      {
        headers: { Prefer: 'outlook.body-content-type="text"' },
      },
      fetcher,
    );
    if (!response.ok || !Array.isArray(response.body?.value))
      throw Error("Microsoft Graph search failed (" + response.status + ")");

    return response.body.value ?? [];
  },
});

export const microsoftMessageToNormalized = (
  message: MicrosoftGraphMessage,
  input: { accountEmail: string },
): NormalizedEmailMessage | null => {
  if (!message.id) return null;
  const fromEmail = graphEmail(message.from);
  const bodyText =
    stripHtml(message.body?.content, true) || message.bodyPreview || null;

  return {
    accountEmail: cleanEmail(input.accountEmail),
    authenticationResults: (message.internetMessageHeaders ?? []).flatMap(
      (item) =>
        item.name?.toLowerCase() === "authentication-results" &&
        item.value !== undefined
          ? [item.value]
          : [],
    ),
    bodyText,
    cc:
      message.ccRecipients
        ?.map((recipient) => ({
          address: graphEmail(recipient),
          name: graphName(recipient),
        }))
        .filter((recipient) => recipient.address) ?? [],
    direction: directionFor(input.accountEmail, fromEmail),
    from: fromEmail
      ? { address: fromEmail, name: graphName(message.from) }
      : null,
    id: `microsoft:${message.id}`,
    occurredAt: parseDate(
      directionFor(input.accountEmail, fromEmail) === "outbound"
        ? message.sentDateTime
        : message.receivedDateTime,
    ),
    provider: "microsoft",
    raw: message,
    snippet: message.bodyPreview ?? null,
    subject: message.subject ?? null,
    threadId: message.conversationId ?? null,
    to:
      message.toRecipients
        ?.map((recipient) => ({
          address: graphEmail(recipient),
          name: graphName(recipient),
        }))
        .filter((recipient) => recipient.address) ?? [],
  };
};

export const microsoftMessagesToNormalized = (
  messages: MicrosoftGraphMessage[],
  input: { accountEmail: string },
) =>
  messages
    .map((message) => microsoftMessageToNormalized(message, input))
    .filter((message): message is NormalizedEmailMessage => message !== null);
