import { TeamsApiError, type TeamsSession } from "../auth/session";
import { ChatsClient } from "./chats";
import type { MessageView } from "./message-parser";

const MAX_MESSAGES = 1_000;
/**
 * Of each sort, chats and channels. Those active since the gap began are read, and so are channels
 * whose last activity is unknown, so many channels can make a catch-up incomplete by themselves.
 */
const MAX_CONVERSATIONS = 80;

export interface MissedMessages {
  /** Oldest first. */
  messages: Array<MessageView & { conversation_id: string }>;
  /** False when a limit or a failed conversation may have left messages out. */
  complete: boolean;
  /** Set when some conversations failed in a way that trying again may fix. */
  retryableError?: string;
}

/** Throws only when trying again may work. */
export async function fetchMissedMessages(
  session: TeamsSession,
  opts: { sinceMs: number; conversationId?: string },
): Promise<MissedMessages> {
  try {
    return await readMissedMessages(session, opts);
  } catch (err) {
    if (err instanceof TeamsApiError && !mayWorkLater(err)) return { messages: [], complete: false };
    throw err;
  }
}

async function readMissedMessages(
  session: TeamsSession,
  opts: { sinceMs: number; conversationId?: string },
): Promise<MissedMessages> {
  const client = new ChatsClient(session);
  if (opts.conversationId) {
    const conversationId = opts.conversationId;
    const res = await client.readMessages({
      conversationId,
      sinceMs: opts.sinceMs,
      limit: MAX_MESSAGES,
      maxLimit: MAX_MESSAGES,
    });
    return {
      messages: res.messages.map((m) => ({ ...m, conversation_id: conversationId })),
      complete: !res.truncated && res.messages.length < MAX_MESSAGES,
    };
  }
  const res = await client.recentMessages({
    since: new Date(opts.sinceMs),
    limit: MAX_MESSAGES,
    maxLimit: MAX_MESSAGES,
    maxChatCandidates: MAX_CONVERSATIONS,
    maxChannelCandidates: MAX_CONVERSATIONS,
    neverThrowFailures: true,
  });
  const failed = res.failed_conversations ?? [];
  const retryable = failed.find(mayWorkLater);
  return {
    messages: res.messages.reverse(),
    complete: !res.truncated && !res.next_cursor && failed.length === 0,
    ...(retryable ? { retryableError: `${retryable.conversation}: ${retryable.error}` } : {}),
  };
}

/** Without a status, the request never got an answer. A 401 is about the sign-in, not the conversation. */
function mayWorkLater({ status }: { status?: number }): boolean {
  return status === undefined || status === 401 || status === 408 || status === 429 || status >= 500;
}
