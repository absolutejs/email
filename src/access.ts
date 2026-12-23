export type EmailScope = {
  tenant: string;
  mailbox: string;
  provider: "gmail" | "microsoft" | "imap" | "resend";
};
export type EmailPurpose = "read" | "send" | "subscription";
export type EmailAccess = EmailScope & {
  lease: (
    request: EmailScope & { purpose: EmailPurpose; target: string },
  ) => Promise<
    EmailScope & { purpose: EmailPurpose; expiresAt: number; secret: string }
  >;
  authorize: (
    request: EmailScope & { purpose: EmailPurpose; target: string },
  ) => Promise<boolean>;
};
export function ensure(x: unknown): asserts x {
  if (!x) throw Error("Invalid email authorization or provider data");
}
export const id = (s: unknown): s is string =>
  typeof s === "string" &&
  !!s.trim() &&
  s.length <= 512 &&
  !/[\x00-\x1f\x7f]/.test(s);
export function scope({ tenant, mailbox, provider }: EmailScope): EmailScope {
  ensure(
    id(tenant) &&
      id(mailbox) &&
      ["gmail", "microsoft", "imap", "resend"].includes(provider),
  );
  return { tenant, mailbox, provider };
}
export const same = (a: EmailScope, b: EmailScope) =>
  a.tenant === b.tenant && a.mailbox === b.mailbox && a.provider === b.provider;
export async function authorize(
  access: EmailAccess,
  provider: EmailScope["provider"],
  purpose: EmailPurpose,
  target: string,
) {
  const expected = scope(access);
  ensure(expected.provider === provider);
  const req = { ...expected, purpose, target };
  try {
    const lease = { ...(await access.lease({ ...req })) };
    ensure(
      same(expected, lease) &&
        lease.purpose === purpose &&
        Number.isSafeInteger(lease.expiresAt) &&
        typeof lease.secret === "string" &&
        lease.secret.length > 0 &&
        lease.secret.length <= 16384,
    );
    ensure(
      (await access.authorize({ ...req })) === true &&
        lease.expiresAt > Date.now() &&
        same(expected, access),
    );
    return lease;
  } catch {
    throw Error("Mailbox credential unavailable or permission denied");
  }
}
export async function bytes(
  body: ReadableStream<Uint8Array> | null,
  max: number,
  signal: AbortSignal,
) {
  ensure(body);
  const reader = body.getReader(),
    chunks: Uint8Array[] = [];
  let size = 0,
    done = false;
  const abort = () => {
    void reader.cancel().catch(() => {});
  };
  signal.addEventListener("abort", abort, { once: true });
  try {
    while (true) {
      signal.throwIfAborted();
      const r = await reader.read();
      signal.throwIfAborted();
      if (r.done) {
        done = true;
        break;
      }
      size += r.value.length;
      ensure(size <= max && chunks.length < 16384);
      chunks.push(r.value.slice());
    }
    return Buffer.concat(chunks, size);
  } finally {
    signal.removeEventListener("abort", abort);
    if (!done) abort();
    reader.releaseLock();
  }
}
const origins = {
  gmail: "https://gmail.googleapis.com",
  microsoft: "https://graph.microsoft.com",
  resend: "https://api.resend.com",
};
export function transport(
  access: EmailAccess,
  provider: keyof typeof origins,
  fetcher: typeof fetch = fetch,
  budget = 32 * 1024 * 1024,
) {
  let remaining = budget;
  return (async (input: RequestInfo | URL, init: RequestInit = {}) => {
    const url = new URL(String(input));
    ensure(
      url.origin === origins[provider] &&
        !url.username &&
        !url.password &&
        !url.hash &&
        url.href.length < 16384,
    );
    const purpose = (init.method ?? "GET") === "GET" ? "read" : "subscription";
    const lease = await authorize(access, provider, purpose, url.href);
    const headers = new Headers(init.headers);
    headers.set("Authorization", "Bearer " + lease.secret);
    const signal = AbortSignal.any([
      AbortSignal.timeout(30000),
      ...(init.signal ? [init.signal] : []),
    ]);
    try {
      signal.throwIfAborted();
      const response = await fetcher(url.href, {
        ...init,
        headers,
        signal,
        redirect: "error",
      });
      ensure(!response.redirected);
      const data = response.body
        ? await bytes(
            response.body,
            Math.min(remaining, 16 * 1024 * 1024),
            signal,
          )
        : null;
      remaining -= data?.length ?? 0;
      ensure(remaining >= 0 && lease.expiresAt > Date.now());
      return new Response(data, {
        status: response.status,
        headers: response.headers,
      });
    } catch {
      throw Error("Email provider request failed");
    }
  }) as typeof fetch;
}
