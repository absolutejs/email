import { describe, expect, test } from "bun:test";
import {
  parseMailbox,
  parseMailboxList,
  replyPreview,
  stripQuotedReply,
} from "./inbound";

describe("parseMailbox", () => {
  test("reads display-name and bare forms", () => {
    expect(parseMailbox("Jane Founder <Jane@Acme.com>")).toEqual({
      address: "jane@acme.com",
      name: "Jane Founder",
    });
    expect(parseMailbox('"Doe, Jane" <jane@acme.com>')).toEqual({
      address: "jane@acme.com",
      name: "Doe, Jane",
    });
    expect(parseMailbox("jane@acme.com")).toEqual({
      address: "jane@acme.com",
      name: null,
    });
    expect(parseMailbox("")).toBeNull();
    expect(parseMailbox("not an address")).toBeNull();
  });

  test("parses header lists and arrays", () => {
    expect(parseMailboxList('a@x.com, "Doe, Jane" <j@y.com>, junk')).toEqual([
      { address: "a@x.com", name: null },
      { address: "j@y.com", name: "Doe, Jane" },
    ]);
    expect(parseMailboxList(["r+abc@reply.example", null, ""])).toEqual([
      { address: "r+abc@reply.example", name: null },
    ]);
  });
});

describe("stripQuotedReply", () => {
  test("keeps only the words above a Gmail attribution", () => {
    const text = [
      "Sounds great — Tuesday works.",
      "",
      "Dan",
      "",
      "On Tue, Sep 1, 2026 at 3:10 PM Jane Founder <",
      "jane@acme.com> wrote:",
      "",
      "> Hi Dan, would you be open to a partnership?",
    ].join("\n");

    expect(stripQuotedReply(text)).toBe("Sounds great — Tuesday works.\n\nDan");
  });

  test("cuts at quoted lines, signatures and Outlook blocks", () => {
    expect(stripQuotedReply("Yes please\n> earlier")).toBe("Yes please");
    expect(stripQuotedReply("Yes please\n-- \nDan Smith\nCEO")).toBe(
      "Yes please",
    );
    expect(
      stripQuotedReply(
        "Yes please\n\n-----Original Message-----\nFrom: Jane\nSent: Monday",
      ),
    ).toBe("Yes please");
    expect(
      stripQuotedReply(
        "Yes please\r\n\r\nFrom: Jane <j@y.com>\r\nSent: Monday",
      ),
    ).toBe("Yes please");
    expect(stripQuotedReply("Yes please\n\nSent from my iPhone")).toBe(
      "Yes please",
    );
  });

  test("returns an empty string for pure quoted history and caps length", () => {
    expect(stripQuotedReply("> nothing new")).toBe("");
    expect(stripQuotedReply(null)).toBe("");
    expect(stripQuotedReply("abcdefghij", { maxLength: 4 })).toBe("abcd");
  });

  test("does not mistake a sentence starting with On for an attribution", () => {
    expect(stripQuotedReply("On balance I think yes.\nLet's talk.")).toBe(
      "On balance I think yes.\nLet's talk.",
    );
  });
});

describe("replyPreview", () => {
  test("collapses whitespace and ellipsizes", () => {
    expect(replyPreview("Sounds\n\ngreat  —  Tuesday works.")).toBe(
      "Sounds great — Tuesday works.",
    );
    expect(replyPreview("abcdefghijklmnop", 8)).toBe("abcdefg…");
  });
});

test("single mailbox rejects combined or malformed recipients", () => {
  for (const input of [
    "a@x.com, b@y.com",
    "a@x.com Bob <b@y.com>",
    "a@x.com@z.com",
    "A <a@x.com,b@y.com>",
    "a@x.com\r\nBcc: b@y.com",
  ])
    expect(parseMailbox(input)).toBeNull();
});
test("lists preserve quoted names, escaped quotes, apostrophes and repeated headers", () => {
  expect(
    parseMailboxList([
      '"Doe, \\"JJ\\"" <j@y.com>, a@x.com',
      "o'neil@x.com; B <b@y.com>",
    ]),
  ).toEqual([
    { address: "j@y.com", name: 'Doe, "JJ"' },
    { address: "a@x.com", name: null },
    { address: "o'neil@x.com", name: null },
    { address: "b@y.com", name: "B" },
  ]);
});
test("Gmail handles repeated recipients and ambiguous senders", async () => {
  const { gmailMessageToNormalized } = await import("./adapters/gmail");
  const message = gmailMessageToNormalized(
    {
      id: "one",
      payload: {
        headers: [
          { name: "from", value: "a@example.com, b@example.com" },
          {
            name: "to",
            value: '"Lee, Pat" <pat@example.com>, bob@example.com',
          },
          { name: "To", value: "sue@example.com" },
        ],
      },
    },
    { accountEmail: "me@example.com" },
  );
  expect(message?.from).toBeNull();
  expect(message?.to.map((item) => item.address)).toEqual([
    "pat@example.com",
    "bob@example.com",
    "sue@example.com",
  ]);
  expect(message?.to[0]?.name).toBe("Lee, Pat");
});
