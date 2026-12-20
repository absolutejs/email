import { expect, test } from "bun:test";
import { findEmailPlaceholder } from "../src/placeholders";

test("locates the first unfinished field without returning email content", () => {
  for (const field of [
    "[Your Engine]",
    "[ your_engine ]",
    "[INSERT COMPANY HERE]",
    "[FirstName]",
    "[companyName]",
    "[your-name]",
    "[Customer pain point]",
    "[link]",
    "[FNAME]",
    "[email address]",
    "[date]",
    "[number]",
    "{{ company }}",
    "{{person.name}}",
    "{{",
    "}}",
    "{first_name}",
    "${contact.name}",
    "*|FNAME|*",
    "%%FIRST_NAME%%",
  ]) {
    const prefix = "🤝 [FYI] ";
    const text = prefix + field + " and [name]";
    expect(findEmailPlaceholder(text)).toEqual({
      start: prefix.length,
      end: prefix.length + field.length,
    });
  }
});

test("leaves ordinary punctuation, labels, references and links alone", () => {
  for (const text of [
    "",
    "[FYI] [Q4] [1] [A/B] [FirstMile]",
    "[Read more](https://example.org)",
    "The [new] program",
    "Hi Jane, see {A, B}.",
    "Costs $10 | 20% off",
    "[".repeat(50000),
  ]) {
    expect(findEmailPlaceholder(text)).toBeNull();
  }
});

test("unrecognized brackets and repeated calls do not hide a later field", () => {
  for (const text of ["[[name]]", "[notes] [name]", "[[unclosed [name]"]) {
    expect(findEmailPlaceholder(text)?.start).toBe(text.indexOf("[name]"));
  }
});
