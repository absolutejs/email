import { fixture } from "../tests/fixture";
import { expect, test } from "bun:test";
import { createGmailMailboxReader, createGraphMailboxReader } from "./mailbox";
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

for (const provider of ["gmail", "microsoft"] as const) {
  test(
    provider + " rejects oversized pages before reading message details",
    async () => {
      let calls = 0;
      const rows = [{ id: "first" }, { id: "second" }];
      const config = {
        access: fixture(provider),
        fetch: Object.assign(
          async () => {
            calls++;
            return Response.json(
              calls === 1
                ? provider === "gmail"
                  ? { messages: rows }
                  : { value: rows }
                : { id: calls === 2 ? "first" : "second" },
            );
          },
          { preconnect: fetch.preconnect },
        ),
      };
      const reader =
        provider === "gmail"
          ? createGmailMailboxReader(config)
          : createGraphMailboxReader(config);
      await expect(
        Promise.resolve(reader.listMessages({ maxResults: 1 })),
      ).rejects.toThrow();
      expect(calls).toBe(1);
    },
  );
}
test("Gmail rejects malformed continuation tokens", async () => {
  for (const nextPageToken of [123, "  "]) {
    const reader = createGmailMailboxReader({
      access: fixture("gmail"),
      fetch: Object.assign(async () => Response.json({ nextPageToken }), {
        preconnect: fetch.preconnect,
      }),
    });
    await expect(Promise.resolve(reader.listMessages())).rejects.toThrow();
  }
});
test("Graph rejects a continuation that repeats the first request", async () => {
  const reader = createGraphMailboxReader({
    access: fixture("microsoft"),
    fetch: Object.assign(
      async (input: RequestInfo | URL) =>
        Response.json({ value: [], "@odata.nextLink": String(input) }),
      { preconnect: fetch.preconnect },
    ),
  });
  await expect(Promise.resolve(reader.listMessages())).rejects.toThrow(
    "advance",
  );
});
