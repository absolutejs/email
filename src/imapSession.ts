import { ImapFlow, type FetchMessageObject } from "imapflow";
import { ensure, id, authorize, type EmailAccess } from "./access";
export async function withImapMailbox<T>(
  config: {
    host: string;
    port?: number | undefined;
    secure?: boolean | undefined;
    user: string;
    mailbox?: string | undefined;
    access: EmailAccess;
  },
  read: (client: ImapFlow) => Promise<T>,
) {
  const { host, user, port = 993, mailbox = "INBOX", access } = config;
  ensure(config.secure !== false && id(host) && id(user) && id(mailbox));
  const target = JSON.stringify([host, port, user, mailbox]);
  const lease = await authorize(access, "imap", "read", target);
  const client = new ImapFlow({
    auth: { user, pass: lease.secret },
    host,
    logger: false,
    port,
    secure: true,
    socketTimeout: 30000,
    connectionTimeout: 10000,
  });
  const check = async () =>
    ensure(
      (await access.authorize({
        provider: "imap",
        tenant: lease.tenant,
        mailbox: lease.mailbox,
        purpose: "read",
        target,
      })) === true && lease.expiresAt > Date.now(),
    );
  const timer = setTimeout(
    () => client.close(),
    Math.min(60000, Math.max(1, lease.expiresAt - Date.now())),
  );
  try {
    await client.connect();
    await check();
    const lock = await client.getMailboxLock(mailbox);
    try {
      await check();
      const result = await read(client);
      await check();
      return result;
    } finally {
      lock.release();
    }
  } catch {
    throw Error("IMAP mailbox read failed");
  } finally {
    clearTimeout(timer);
    client.close();
  }
}
export async function readImapPage(
  client: ImapFlow,
  cursor: string | null | undefined,
  limit: number,
  source: boolean,
  recent: boolean,
) {
  const box = client.mailbox;
  ensure(
    box &&
      box.uidValidity &&
      Number.isSafeInteger(box.uidNext) &&
      box.uidNext >= 1 &&
      Number.isSafeInteger(limit) &&
      limit >= 1 &&
      limit <= 500,
  );
  const validity = String(box.uidValidity),
    end = box.uidNext - 1;
  const [v, u] = cursor?.split(":") ?? [validity, "0"];
  const start = Number(u);
  const items: FetchMessageObject[] = [];
  if (
    cursor != null &&
    (!/^\d+:\d+$/.test(cursor) ||
      v !== validity ||
      !Number.isSafeInteger(start) ||
      start > end)
  )
    return { expired: true, cursor, items, more: false, validity };
  let highest = start,
    total = 0;
  if (box.exists && end > start) {
    const last = Math.min(end, start + 4096);
    const range = recent
      ? Math.max(1, box.exists - limit + 1) + ":*"
      : start + 1 + ":" + last;
    const sizes = new Map<number, number>();
    for await (const m of client.fetch(
      range,
      { uid: true, size: true },
      { uid: !recent },
    )) {
      ensure(
        Number.isSafeInteger(m.uid) &&
          m.uid > start &&
          m.uid <= end &&
          Number.isSafeInteger(m.size) &&
          sizes.size < 4096,
      );
      sizes.set(m.uid, m.size!);
    }
    const ids = [...sizes.keys()].sort((a, b) => a - b).slice(0, limit);
    for (const uid of ids) {
      total += sizes.get(uid)!;
      ensure(total <= 16 * 1024 * 1024);
    }
    if (ids.length) {
      for await (const m of client.fetch(
        ids,
        source
          ? { uid: true, source: true }
          : {
              uid: true,
              bodyParts: ["text"],
              envelope: true,
              headers: ["authentication-results"],
              internalDate: true,
            },
        { uid: true },
      )) {
        ensure(ids.includes(m.uid) && !items.some((x) => x.uid === m.uid));
        items.push(m);
      }
      ensure(items.length === ids.length);
      items.sort((a, b) => a.uid - b.uid);
    }
    highest = recent ? end : sizes.size > limit ? ids[ids.length - 1]! : last;
  } else highest = end;
  return {
    expired: false,
    cursor: validity + ":" + highest,
    more: highest < end,
    items,
    validity,
  };
}
