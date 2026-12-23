import { transport, type EmailAccess } from "./access";
import type { EmailAddress, EmailFetch, FetchJsonResult } from "./types";
import {
  emailStatusKind,
  recordEmailFailure,
  recordEmailSuccess,
} from "./healthLog";

export const cleanEmail = (value: string | null | undefined) =>
  (value ?? "").trim().toLowerCase();

export const stripHtml = (
  value: string | null | undefined,
  preserveLines = false,
) =>
  (value ?? "")
    .replace(/<style[\s\S]*?<\/style>/giu, " ")
    .replace(/<script[\s\S]*?<\/script>/giu, " ")
    .replace(
      /<\/?(?:p|div|tr|td|h[1-6]|br|li|table)\b[^>]*>/giu,
      preserveLines ? "\n" : " ",
    )
    .replace(/<[^>]+>/gu, " ")
    .replace(/&nbsp;/giu, " ")
    .replace(/&amp;/giu, "&")
    .replace(/&lt;/giu, "<")
    .replace(/&gt;/giu, ">")
    .replace(preserveLines ? /[ \t]+/gu : /\s+/gu, " ")
    .trim();

export const parseDate = (value: string | number | undefined) => {
  if (value === undefined) return new Date(Number.NaN);
  const parsed = new Date(
    typeof value === "string" && /^\d+$/u.test(value) ? Number(value) : value,
  );

  return parsed;
};

export const directionFor = (accountEmail: string, from?: string | null) =>
  cleanEmail(from) === cleanEmail(accountEmail) ? "outbound" : "inbound";

export const firstAddress = (addresses: EmailAddress[]) =>
  cleanEmail(addresses[0]?.address);

/** Which account API a request goes to, for the health log. */
const apiProvider = (input: string) => {
  if (input.startsWith("https://gmail.googleapis.com/")) return "Gmail";
  if (input.startsWith("https://graph.microsoft.com/")) return "Microsoft 365";

  return undefined;
};

export const fetchJson = async <T>(
  input: string,
  access: EmailAccess,
  init?: RequestInit,
  fetcher: EmailFetch = fetch,
): Promise<FetchJsonResult<T>> => {
  const provider = apiProvider(input);
  if (!provider) throw Error("Unexpected email origin");
  const response = await transport(
    access,
    provider === "Gmail" ? "gmail" : "microsoft",
    fetcher,
  )(input, {
    ...init,
    headers: {
      "Content-Type": "application/json",
      ...(init?.headers ?? {}),
    },
  }).catch(() => null);

  const status = response?.status ?? 0;
  if (provider && (response?.ok || status === 404))
    recordEmailSuccess("mailbox", { provider });
  else if (provider)
    recordEmailFailure(
      "mailbox",
      emailStatusKind(status),
      `${provider} answered ${status || "nothing"}`,
      { provider },
    );
  if (!response) return { body: null, ok: false, status: 0 };
  const body = (await response.json().catch(() => null)) as T | null;

  return { body, ok: response.ok, status: response.status };
};
