import { fixture } from "../tests/fixture";
import { expect, test } from "bun:test";
import { createGraphMailboxReader } from "./mailbox";
test("Graph follows a mailbox continuation without forwarding credentials elsewhere", async () => {
  const seen: string[] = [];
  const url = "https://graph.microsoft.com/v1.0/me/messages?$skiptoken=test";
  const reader = createGraphMailboxReader({
    access: fixture("microsoft"),
    fetch: Object.assign(
      async (input: RequestInfo | URL, init?: RequestInit) => {
        seen.push(String(input));
        expect(init?.redirect).toBe("error");
        return Response.json({ value: [] });
      },
      { preconnect: fetch.preconnect },
    ),
  });
  expect(await reader.listMessages({ cursor: url })).toEqual({
    messages: [],
    nextCursor: undefined,
  });
  await expect(
    Promise.resolve(
      reader.listMessages({ cursor: "https://example.org/me/messages" }),
    ),
  ).rejects.toThrow("continuation");
  expect(seen).toEqual([url]);
});
