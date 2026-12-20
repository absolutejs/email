/**
 * First likely unfilled merge field in plain text. Offsets use String.slice
 * conventions so callers can point to the field without logging email content.
 * Keep delimiters out of each scan to avoid backtracking across repeated opens.
 */
const mergeField =
  /\{\{[^{}]*\}\}|\{\{|\}\}|\$\{[^{}]*\}|\*\|[^|\r\n]+\|\*|%%[\w.-]+%%|\[[^\[\]]*\]|\{[\w.-]+\}/gu;
const fieldLabel =
  /^(?:your|our|their|his|her|my|recipient|sender|prospect|partner|client|customer|contact|insert|enter|add|replace|fill|provide|name|first|last|full|number|email|date|time|link|url|company|business|organization|product|service|offer|benefit|industry|phone|title|role|location|signature|salutation|personalize|placeholder|custom|specific|example|tbd|xxx)(?:$|[\s_.:/-])/iu;
const compactName =
  /^(?:(?:first|last|full|given|family|company|business|partner|contact|recipient|sender|your)name|fname|lname|emailaddress|phonenumber|jobtitle|companyurl)$/iu;

export function findEmailPlaceholder(
  text: string,
): { start: number; end: number } | null {
  for (const match of text.matchAll(mergeField)) {
    const token = match[0];
    if (
      token.startsWith("[") ||
      (token.startsWith("{") && !token.startsWith("{{"))
    ) {
      const label = token.slice(1, -1).trim();
      if (!fieldLabel.test(label) && !compactName.test(label)) continue;
    }
    return { start: match.index, end: match.index + token.length };
  }
  return null;
}
