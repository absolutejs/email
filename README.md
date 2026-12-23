# @absolutejs/email

The Gmail adapter can also locate a tagged delivery canary across Inbox, Spam,
Trash, and other labels with `findGmailMessagePlacement`. The host application
owns canary scheduling, mailbox credentials, alert policy, and persistence.

Provider-neutral email sync adapters for AbsoluteJS applications.

This package owns the provider mechanics:

- Gmail REST sync, `users.watch`, and Pub/Sub payload parsing
- Microsoft Graph message delta sync and subscription notification parsing
- IMAP over TLS for custom mailbox providers
- Normalized message shapes that host apps can persist, score, filter, or enrich

Host applications own product policy:

- user consent and privacy controls
- credential storage
- business-specific relevance scoring
- database persistence
- queue scheduling and UI

## Check outgoing copy for unfinished fields

The browser-safe `@absolutejs/email/placeholders` entry point checks one plain
text string at a time. Use it on the subject and body after rendering templates.
It returns the first likely field's UTF-16 offsets or `null`. Use the offsets
for highlighting and keep the text out of logs.

```ts
import { findEmailPlaceholder } from "@absolutejs/email/placeholders";

const issue = findEmailPlaceholder("Hello [Your Name]");
if (issue) input.setSelectionRange(issue.start, issue.end);
```

This optional heuristic recognizes common merge delimiters and English field
labels. Custom syntax can be missed and literal template examples can match.
The sending adapters do not apply this check automatically.

## Tool-confined verification codes

`@absolutejs/email/verification` provides deterministic Gmail, Microsoft Graph,
and IMAP lookups plus a strict parser for Agent Exchange source adapters. It is a
library API, deliberately absent from the package's model-facing manifest tools.

The main verification entry point is browser-safe for Gmail and Microsoft Graph.
Import the server-only IMAP lookup from `@absolutejs/email/verification/imap` so
browser bundles never pull in Node TLS or `imapflow`.

Profiles bind a mailbox lookup to exact HTTPS origins, provider names, sender
addresses, trusted RFC 8601 authentication services, aligned DMARC results,
subject markers, body markers, a short time window, and one code length.
Retrieval fails closed on missing or duplicated authentication evidence,
unavailable candidates, excessive candidate/body sizes, no match, more than one
matching message, or more than one marker-bound code occurrence.

```ts
import {
  createGmailVerificationMessageLookup,
  retrieveEmailVerificationCode,
} from "@absolutejs/email/verification";

const result = await retrieveEmailVerificationCode(
  createGmailVerificationMessageLookup({ accountEmail, client: gmail }),
  {
    accountEmail,
    expectedOrigin: "https://accounts.example.com",
    notBefore: new Date(requestCreatedAt),
    notAfter: new Date(requestExpiresAt),
    profile: {
      bodyMarkers: ["verification code"],
      id: "accounts-example-six-digit-v1",
      origins: ["https://accounts.example.com"],
      providers: ["gmail"],
      senderAddresses: ["security@example.com"],
      senderAuthentication: {
        allowedHeaderFromDomains: ["example.com"],
        trustedAuthservIds: ["mx.mailbox.example"],
      },
      subjectIncludesAny: ["sign in"],
    },
  },
);

// Pass result.bytes directly to a trusted sink or E2EE envelope. Do not stringify
// it, log it, add it to a prompt, or return it from an agent tool.
result.bytes.fill(0);
```

`trustedAuthservIds` is deployment-specific. Configure only the authserv-id
inserted inside your mailbox provider's trusted boundary; never copy an
untrusted `Authentication-Results` header from farther upstream. The required
DMARC pass must align exactly with both the visible sender domain and an
allowlisted domain. For cross-agent requests, also pass an unpredictable
request challenge through `requiredBodyText`; time-only correlation is weaker.

Email codes remain bearer values and are not phishing-resistant. Prefer OAuth,
passkeys, or provider-native delegated actions whenever the upstream service
supports them.

## Health checks

`@absolutejs/email/health` gives `@absolutejs/health` this package's own
checks, described so a status page can import them from `/readyz/describe`.
Nothing to wire: every Gmail send, mailbox read, push subscription and inbound
webhook is recorded as it happens, per process.

```ts
import { createHealthChecker } from "@absolutejs/health";
import { createEmailHealthChecks } from "@absolutejs/email/health";

const checker = createHealthChecker({
  checks: createEmailHealthChecks({ group: "Email" }),
});
```

Quiet is never broken: an app that hasn't sent or read mail passes.

| Check                              | Audience | Impact         | Fails when                                                                                                                   |
| ---------------------------------- | -------- | -------------- | ---------------------------------------------------------------------------------------------------------------------------- |
| `email_sending` "Email sending"    | public   | partial outage | Gmail refuses the account (401/403, fails at once until a send succeeds), or 3 sends in a row fail                           |
| `email_mailbox_reads` "Inbox sync" | public   | degraded       | Gmail, Microsoft 365, IMAP or Resend refuses the account, or one provider's reads fail 3 in a row; rate limits only warn     |
| `email_push_subscriptions`         | team     | degraded       | a Gmail watch or Graph subscription ran out without being renewed, or renewals fail 3 in a row                               |
| `email_inbound_webhooks`           | team     | degraded       | every recent notification is rejected (wrong Graph client state, unreadable Pub/Sub or Resend events); stray junk only warns |

Options: `windowMs` (5 min), `failAfter` (3), `graceMs` (2 min after start a
failing check passes with `observed.wouldBe`), `exclude`, and `describe` to
change any check's title, impact, audience, group or summary.

## Install

```bash
bun add @absolutejs/email
```

## Gmail

```ts
import {
  createGmailClient,
  gmailMessagesToNormalized,
  parseGmailPubSubWebhook,
} from "@absolutejs/email";

const client = createGmailClient(access);
const { messages, cursor } = await client.listHistory({ cursor: historyId });
const normalized = await gmailMessagesToNormalized(client, messages, {
  accountEmail: "member@example.com",
});
```

## Microsoft Graph

```ts
import {
  createMicrosoftGraphEmailClient,
  microsoftMessagesToNormalized,
} from "@absolutejs/email";

const client = createMicrosoftGraphEmailClient(access);
const { messages, cursor } = await client.listDelta();
const normalized = microsoftMessagesToNormalized(messages, {
  accountEmail: "member@example.com",
});
```

## Inbound mail (Resend)

Resend's `email.received` webhook carries metadata only; the body and headers
come from the receiving API. `resolveResendInboundEmail` does both and returns
a provider-neutral `InboundEmailMessage`. `stripQuotedReply` isolates the
sender's own words (quoted history, signatures, mobile sign-offs and Outlook
header blocks removed) so a host can act on a reply or preview it.

```ts
import { resolveResendInboundEmail, stripQuotedReply } from "@absolutejs/email";

const email = await resolveResendInboundEmail(access, verifiedWebhookBody);
if (email) {
  const alias = email.to.find((to) => to.address.startsWith("r+"));
  const words = stripQuotedReply(email.text, { maxLength: 4000 });
  // route by alias, dedupe on email.emailId, thread on email.inReplyTo
}
```

## IMAP

```ts
import { fetchImapMessages } from "@absolutejs/email";

const result = await fetchImapMessages({
  accountEmail: "member@example.com",
  access,
  user: "member@example.com",
  host: "imap.fastmail.com",
  port: 993,
  secure: true,
});
```

Verification profiles may opt into `codeLayout: "standalone-after-marker"` for
messages that display the code on its own line after introductory text. An exact
configured body marker must precede the code within 512 characters. Multiple codes
or matching messages remain ambiguous and fail closed. Sender authentication,
recipient, service origin, subject, time window and candidate limits still apply.
Gmail and Microsoft HTML normalization preserves block boundaries for this layout.
The default layout remains a code immediately following its configured marker.

## Host-controlled Gmail sending

`sendGmailMessage(message, { access, approve, ledger, signal })` sends a plain-text MIME message with up to five attachments (10 MB total). Use a host-issued access lease and a durable ledger. A custom fetch implementation must never replay writes or follow redirects. `buildOutgoingMime` is available for inspection. Supply a stable RFC Message-ID, and both `threadId` and `inReplyTo` for replies.

Sending is a single attempt. `EmailSendError.outcome` distinguishes explicit rejection from `unknown`; never automatically retry an unknown send. Gmail's Message-ID is for reconciliation, not an idempotency guarantee. Hosts must gate exact input through approval and use durable execution before invoking this API.

The /mailbox entry point exports createGmailMailboxReader, createGraphMailboxReader and createIMAPMailboxReader for message listing. Gmail and Graph include file attachments and support continuation cursors scoped to the selected mailbox. IMAP returns a bounded window with message bodies. The default IMAP reader shares the managed mailbox session used by the existing incremental adapter.

## Migration to 0.15

Stop older workers first. No OAuth refresh or credential database is bundled. All live clients, including mailbox and verification readers, use host-issued EmailAccess. Bind a verified tenant, mailbox ID and provider to a trusted client. For each request lease receives that scope plus purpose and target and returns the same scope and purpose, a short-lived secret and expiresAt in epoch milliseconds. Implement authorize as a live permission check for the exact target and purpose. Resolve and rotate credentials through the host broker. Keep targets, raw notifications, tokens and cursors out of logs. IMAP uses a leased TLS session per page with a hard lifetime and permission checks during the session. Custom transports are trusted and must honor abort, exact targets and redirect rejection. The generic fetchJson helper is internal.

### Delivery

Install TOOL_LEDGER_SCHEMA_SQL from @absolutejs/reliability 0.2.3. Use createPostgresToolLedger with a transaction runner, tenant, mailbox as account and protected results.save/load. Keep independent business key namespaces for sends and events. Equivalent backends must provide durable exact-input matching, single-use approvals, replay of verified results and reviewed resolution. In-memory doubles are for offline tests only.

For sendGmailMessage provide approve(scope, message, fingerprint). Verify sender rights and the entire message including attachments against an independent grant. Return tenant, account, stable businessKey, authorizationId and expiresAt. Use the same business key for the same action across workers. Rechecks must return the same authorization and expiry. Never resubmit after uncertainty. Inspect ledger.pending(), stop outstanding workers, verify independent evidence and call resolve with the returned reviewId, businessKey, actor, evidence and reason. Confirm only with an exact verified result. A verified no-effect decision requires a new authorization before another attempt. Reconcile all old sends with provider records before cutover.

### Sync

Apply EMAIL_SYNC_SQL and createPostgresEmailPageStore. Supply a protected cursor codec bound to the provided context, live authorize checks and accept(tx, scope, revision, messages). Persist the entire page or enqueue an outbox using that same transaction. Never perform external effects there. Call syncEmailPage(scope, store, read) with a trusted adapter bound to that same tenant, provider, mailbox and stream. Use distinct stream IDs per folder and filter. The reader receives the authoritative cursor. Preserve Graph removal entries and bind folderId explicitly (default inbox). Graph uses per-folder delta URLs. Gmail history needs a verified baseline from a full sync. Watch renewal alone cannot advance the checkpoint. IMAP cursors include UIDVALIDITY and UID. Follow more even on sparse pages. Raw IMAP search expressions are retired.

Inventory old checkpoints offline. Never copy an unscoped cursor or a bare IMAP UID. Rebuild and verify a full baseline before reset(scope, expectedRevision, {actor, evidence, reason, baseline}). Null starts an initial scan for Graph or IMAP. Authorize reset only after independent review. Expired cursors block sync until reviewed. Old memory stores have no reliable revision history. The new memory fixture requires synthetic mode and a matching prior revision. Manifest status tools use a host read-only scoped state view.

### Webhooks

All parse helpers and resolveResendInboundEmail are untrusted conversions. Use ingestEmailWebhook(request, options) on the original POST with a fixed owner, provider binding, Reliability ledger, authorize and handle. Bind the endpoint to a single trusted mailbox. Authorize the event identity and fingerprint and return a single-use authorizationId and stable expiresAt. Use handle to accept work durably. Review uncertain events like sends. Cap the raw request at 512 KiB. Never trust a caller-supplied verification key.

- Gmail requires Pub/Sub OIDC, configured audience, serviceAccount, subscription and accountEmail. Supply keys using jose createRemoteJWKSet with trusted Google signing keys. Push messages only request sync from stored history.
- Graph requires one tenant and application per batch, a rich subscription with encrypted resource data, validation token, directoryId, audience, subscription and clientState. Supply trusted Microsoft signing keys for that tenant. Configure subscription resource selection and rich certificate options. Basic notifications are excluded. Token validation authenticates the publisher. Treat each batch solely as a sync hint and use authoritative delta reads for mail. The batch digest excludes the renewable validation token.
- Resend requires the Svix signing secret and exact recipient. Verify the original bytes before accepting the event. Use a scoped Resend lease for body retrieval.

Run bash tests/verifyPostgres.sh with Docker to exercise synthetic credentials, provider signatures, a lost receipt, conflicting webhook deliveries and concurrent checkpoint acceptance. No live email provider is needed.
