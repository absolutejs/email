import { createHash } from "node:crypto";
import { ensure, id, scope, type EmailScope } from "./access";
import {
  toolFingerprint,
  type SqlClient,
  type TransactionRunner,
} from "@absolutejs/reliability";
import type { EmailDeltaResult } from "./types";

export type SyncScope = EmailScope & { stream: string };
export type EmailCheckpoint = {
  revision: number;
  cursor: string | null;
  review: boolean;
};
export type EmailSyncReview = {
  actor: string;
  reason: string;
  evidence: string;
  baseline: string | null;
};
export type EmailPageStore<T> = {
  durable: true;
  inspect: (scope: SyncScope) => Promise<EmailCheckpoint>;
  commit: (
    scope: SyncScope,
    revision: number,
    page: EmailDeltaResult<T>,
  ) => Promise<EmailCheckpoint>;
  reset: (
    scope: SyncScope,
    revision: number,
    review: EmailSyncReview,
  ) => Promise<EmailCheckpoint>;
};
export const EMAIL_SYNC_SQL = `CREATE TABLE IF NOT EXISTS absolute_email_checkpoint(
 key text PRIMARY KEY, revision bigint NOT NULL, cursor text, review boolean NOT NULL
);
CREATE TABLE IF NOT EXISTS absolute_email_review(
 key text NOT NULL, revision bigint NOT NULL, actor text NOT NULL, reason text NOT NULL, evidence text NOT NULL, recorded_at timestamptz NOT NULL DEFAULT now(), PRIMARY KEY(key,revision)
);`;
function normalize(s: SyncScope) {
  ensure(id(s.stream));
  return { ...scope(s), stream: s.stream };
}
const cursor = (c: unknown): c is string =>
  typeof c === "string" && !!c.trim() && c.length <= 16384 && !c.includes("\0");
export function createPostgresEmailPageStore<T>(options: {
  runner: TransactionRunner;
  codec: {
    seal: (value: string, binding: string) => Promise<string>;
    open: (value: string, binding: string) => Promise<string>;
  };
  authorize: (
    scope: SyncScope,
    action: "inspect" | "commit" | "reset",
    revision: number,
    review?: EmailSyncReview,
  ) => Promise<boolean>;
  accept: (
    tx: SqlClient,
    scope: SyncScope,
    revision: number,
    messages: T[],
  ) => Promise<void>;
}): EmailPageStore<T> {
  const { runner, codec, authorize, accept } = options;
  ensure(
    typeof runner?.transaction === "function" &&
      typeof codec?.open === "function" &&
      typeof codec.seal === "function" &&
      typeof authorize === "function" &&
      typeof accept === "function",
  );
  async function operate(
    input: SyncScope,
    expected?: number,
    page?: EmailDeltaResult<T>,
    decision?: EmailSyncReview,
  ) {
    const owner = normalize(input),
      key = createHash("sha256")
        .update(toolFingerprint("email.sync", owner))
        .digest("hex");
    const change = page ? "commit" : decision ? "reset" : "inspect";
    if (change !== "inspect")
      ensure(Number.isSafeInteger(expected) && expected! >= 0);
    return runner.transaction(async (tx) => {
      if (change !== "inspect")
        await tx.query(
          "INSERT INTO absolute_email_checkpoint VALUES($1,0,NULL,false) ON CONFLICT DO NOTHING",
          [key],
        );
      const row = (
        await tx.query(
          "SELECT revision,cursor,review FROM absolute_email_checkpoint WHERE key=$1 FOR UPDATE",
          [key],
        )
      ).rows[0];
      const rev = Number(row?.revision ?? 0);
      ensure(
        Number.isSafeInteger(rev) &&
          rev >= 0 &&
          rev < Number.MAX_SAFE_INTEGER &&
          (change === "inspect" || expected === rev),
      );
      const permitted = async () =>
        ensure(
          (await authorize(
            { ...owner },
            change,
            rev,
            structuredClone(decision),
          )) === true,
        );
      await permitted();
      const prior =
        row?.cursor === null || !row
          ? null
          : await codec.open(String(row.cursor), key + "." + rev);
      ensure(prior === null || cursor(prior));
      if (change === "inspect")
        return { revision: rev, cursor: prior, review: row?.review === true };
      let next: string | null,
        review = false;
      if (decision) {
        ensure(
          [decision.actor, decision.reason, decision.evidence].every(id) &&
            (decision.baseline === null || cursor(decision.baseline)),
        );
        next = decision.baseline;
        await tx.query(
          "INSERT INTO absolute_email_review(key,revision,actor,reason,evidence) VALUES($1,$2,$3,$4,$5)",
          [key, rev + 1, decision.actor, decision.reason, decision.evidence],
        );
      } else {
        ensure(
          page &&
            row?.review === false &&
            Array.isArray(page.messages) &&
            page.messages.length <= 10000,
        );
        review = page.expired === true;
        if (review) {
          ensure(page.messages.length === 0);
          next = prior;
        } else {
          ensure(cursor(page.cursor));
          next = page.cursor;
          if (prior && owner.provider === "gmail")
            ensure(
              /^\d+$/.test(prior) &&
                /^\d+$/.test(next) &&
                BigInt(next) >= BigInt(prior),
            );
          if (prior && owner.provider === "imap") {
            const [v, u] = prior.split(":"),
              [nv, nu] = next.split(":");
            ensure(v === nv && Number(nu) >= Number(u));
          }
          ensure(!page.messages.length || next !== prior);
          await accept(tx, { ...owner }, rev + 1, page.messages);
        }
      }
      const sealed =
        next === null ? null : await codec.seal(next, key + "." + (rev + 1));
      if (next !== null)
        ensure(
          typeof sealed === "string" &&
            !!sealed &&
            sealed !== next &&
            (await codec.open(sealed, key + "." + (rev + 1))) === next,
        );
      await permitted();
      ensure(
        (
          await tx.query(
            "UPDATE absolute_email_checkpoint SET revision=revision+1,cursor=$2,review=$3 WHERE key=$1 AND revision=$4 RETURNING revision",
            [key, sealed, review, rev],
          )
        ).rows.length === 1,
      );
      return { revision: rev + 1, cursor: next, review };
    });
  }
  return {
    durable: true,
    inspect: (s) => operate(s),
    commit: (s, r, p) => operate(s, r, structuredClone(p)),
    reset: (s, r, d) => operate(s, r, undefined, structuredClone(d)),
  };
}

export async function syncEmailPage<T>(
  input: SyncScope,
  store: EmailPageStore<T>,
  read: (cursor: string | null) => Promise<EmailDeltaResult<T>>,
) {
  const owner = normalize(input);
  ensure(store.durable === true);
  const prior = await store.inspect({ ...owner });
  if (prior.review) throw Error("Mailbox resync requires review");
  const page = await read(prior.cursor);
  return store.commit(owner, prior.revision, page);
}
