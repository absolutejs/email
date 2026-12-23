import { readImapPage, withImapMailbox } from "../imapSession";
import type { NormalizedEmailMessage } from "../types";
import { cleanEmail, directionFor, parseDate } from "../utils";
import { observeMailboxReads } from "../healthLog";

const DEFAULT_LIMIT = 100;

export type ImapMailboxConfig = {
  accountEmail: string;
  user: string;
  access: import("../access").EmailAccess;
  host: string;
  mailbox?: string;
  port?: number;
  secure?: boolean;
};

export type ImapFetchOptions = {
  cursor?: string | null;
  limit?: number;
  since?: Date;
};

export type ImapFetchResult = {
  expired?: boolean;
  more?: boolean;
  cursor?: string | null;
  messages: NormalizedEmailMessage[];
};

const addressList = (
  value:
    | {
        address?: string;
        name?: string;
      }[]
    | undefined,
) =>
  (value ?? [])
    .map((item) => ({
      address: cleanEmail(item.address),
      name: item.name ?? null,
    }))
    .filter((item) => item.address);

const authenticationResultsFromHeaders = (headers: Buffer | undefined) =>
  (headers?.toString("utf8") ?? "")
    .replace(/\r?\n[\t ]+/gu, " ")
    .split(/\r?\n/gu)
    .flatMap((line) => {
      const separator = line.indexOf(":");
      return separator > 0 &&
        line.slice(0, separator).toLowerCase() === "authentication-results"
        ? [line.slice(separator + 1).trim()]
        : [];
    });

export const fetchImapMessages = async (
  config: ImapMailboxConfig,
  options: ImapFetchOptions = {},
): Promise<ImapFetchResult> =>
  observeMailboxReads("IMAP", {
    listMessages: () => readImapMessages(config, options),
  }).listMessages();

const readImapMessages = async (
  config: ImapMailboxConfig,
  options: ImapFetchOptions,
): Promise<ImapFetchResult> => {
  return withImapMailbox(config, async (client) => {
    const page = await readImapPage(
      client,
      options.cursor,
      options.limit ?? DEFAULT_LIMIT,
      false,
      !!options.since && !options.cursor,
    );
    const messages: NormalizedEmailMessage[] = [];
    for (const message of page.items) {
      const occurredAt = parseDate(
        message.internalDate instanceof Date
          ? message.internalDate.toISOString()
          : message.internalDate,
      );
      if (
        options.since &&
        (!Number.isFinite(occurredAt.getTime()) || occurredAt < options.since)
      ) {
        continue;
      }
      const text = message.bodyParts?.get("text")?.toString("utf8") ?? null;
      const from = addressList(message.envelope?.from)[0] ?? null;

      messages.push({
        accountEmail: cleanEmail(config.accountEmail),
        authenticationResults: authenticationResultsFromHeaders(
          message.headers,
        ),
        bodyText: text,
        direction: directionFor(config.accountEmail, from?.address),
        from,
        id: `imap:${config.accountEmail}:${page.validity}:${message.uid}`,
        occurredAt,
        provider: "imap",
        raw: { uid: message.uid },
        snippet: text ? text.slice(0, 240) : null,
        subject: message.envelope?.subject ?? null,
        threadId: message.envelope?.messageId ?? null,
        to: addressList(message.envelope?.to),
      });
    }

    return {
      cursor: page.cursor,
      expired: page.expired,
      more: page.more,
      messages,
    };
  });
};
