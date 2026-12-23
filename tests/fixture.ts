import type { EmailAccess } from "../src/access";
export const fixture = (provider: EmailAccess["provider"]): EmailAccess => ({
  provider,
  tenant: "test",
  mailbox: "fixture",
  authorize: async () => true,
  lease: async (req) => ({
    ...req,
    expiresAt: Date.now() + 60000,
    secret: "secret-token",
  }),
});
