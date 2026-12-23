import { ensure, id } from "../access";
export type EmailSyncState = {
  tenant: string;
  accountEmail: string;
  provider: string;
  stream: string;
  revision: number;
  cursor?: string | null;
  subscriptionExpiration?: Date | null;
  subscriptionId?: string | null;
};
type Identity = Pick<
  EmailSyncState,
  "tenant" | "accountEmail" | "provider" | "stream"
>;
export type EmailSyncStateStore = {
  get: (owner: Identity) => Promise<EmailSyncState | null>;
};
export function createInMemoryEmailSyncStateStore(options: {
  synthetic: true;
}) {
  ensure(options?.synthetic === true);
  const map = new Map<string, EmailSyncState>();
  function key({ tenant, provider, accountEmail, stream }: Identity) {
    ensure([tenant, provider, accountEmail, stream].every(id));
    return JSON.stringify([
      tenant,
      provider,
      accountEmail.toLowerCase(),
      stream,
    ]);
  }
  return {
    get: async (owner: Identity) =>
      structuredClone(map.get(key(owner)) ?? null),
    set: async (state: EmailSyncState) => {
      const k = key(state);
      ensure(state.revision === (map.get(k)?.revision ?? 0) + 1);
      map.set(k, structuredClone(state));
    },
  };
}
