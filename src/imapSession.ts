import { ImapFlow } from "imapflow";
import type { ImapMailboxConfig } from "./adapters/imap";

/** Always release the selected mailbox and close the provider session. */
export async function withImapMailbox<T>(
  config: Omit<ImapMailboxConfig, "accountEmail">,
  read: (client: ImapFlow) => Promise<T>,
): Promise<T> {
  const client = new ImapFlow({
    auth: config.auth,
    host: config.host,
    logger: false,
    port: config.port ?? 993,
    secure: config.secure ?? true,
  });
  await client.connect();
  try {
    const lock = await client.getMailboxLock(config.mailbox ?? "INBOX");
    try {
      return await read(client);
    } finally {
      lock.release();
    }
  } finally {
    await client.logout().catch(() => undefined);
  }
}
