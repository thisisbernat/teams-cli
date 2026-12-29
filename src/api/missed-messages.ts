import type { TeamsSession } from "../auth/session";
import { ChatsClient } from "./chats";
import type { MessageView } from "./message-parser";

/** The most messages `readMessages` and `recentMessages` return at once. */
const MAX_MESSAGES = 200;

export interface MissedMessages {
  /** Oldest first. */
  messages: Array<MessageView & { conversation_id: string }>;
  /** False when a limit or a failed conversation may have left messages out. */
  complete: boolean;
}

export async function fetchMissedMessages(
  session: TeamsSession,
  opts: { sinceMs: number; conversationId?: string },
): Promise<MissedMessages> {
  const client = new ChatsClient(session);
  if (opts.conversationId) {
    const conversationId = opts.conversationId;
    const res = await client.readMessages({ conversationId, sinceMs: opts.sinceMs, limit: MAX_MESSAGES });
    return {
      messages: res.messages.map((m) => ({ ...m, conversation_id: conversationId })),
      complete: !res.truncated && res.messages.length < MAX_MESSAGES,
    };
  }
  const res = await client.recentMessages({ since: new Date(opts.sinceMs), limit: MAX_MESSAGES });
  return {
    messages: res.messages.reverse(),
    complete: !res.truncated && !res.next_cursor && !res.failed_conversations?.length,
  };
}
