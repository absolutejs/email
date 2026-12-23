import { recordEmailFailure, recordEmailSuccess } from "../healthLog";
export type MicrosoftGraphWebhookBody = {
  value?: {
    clientState?: string;
    subscriptionId?: string;
  }[];
};

export type MicrosoftGraphWebhookPayload = {
  clientState?: string;
  subscriptionId: string;
};

/** Untrusted normalization only. Use ingestEmailWebhook before accepting any event. */
export const parseMicrosoftGraphWebhook = (
  body: MicrosoftGraphWebhookBody,
  expectedClientState?: string | null,
) => {
  const items = body.value ?? [];
  const accepted = items.filter(
    (item): item is MicrosoftGraphWebhookPayload =>
      Boolean(item.subscriptionId) &&
      (!expectedClientState || item.clientState === expectedClientState),
  );
  const provider = { provider: "Microsoft 365" };
  if (accepted.length > 0) recordEmailSuccess("inbound", provider);
  else if (items.length > 0)
    recordEmailFailure(
      "inbound",
      "rejected",
      "client state did not match",
      provider,
    );

  return accepted;
};
