import { Action, ActionPanel, Icon, Keyboard, List } from "@raycast/api";
import { useCachedPromise, usePromise } from "@raycast/utils";
import { useState } from "react";
import { chatLink, isWebLink, messageLink } from "../lib/links";
import { getMe, readMessages } from "../lib/teams";
import { escapeMarkdown, messageMarkdown, messageSummary } from "../lib/text";
import { shortDateTime } from "../lib/time";
import { ComposeForm } from "./compose-form";
import { ErrorView } from "./error-view";
import { OpenInTeams } from "./open-in-teams";
import { useDeletions } from "./use-deletions";

const PAGE = 30;
const MAX_MESSAGES = 200;

export interface ConversationTarget {
  id: string;
  name: string;
  isChannel: boolean;
  /** Limits a channel to one thread. */
  threadRootId?: string;
  /** Starts at this message instead of the newest one. */
  upTo?: string;
}

export function Conversation({ target }: { target: ConversationTarget }) {
  const [limit, setLimit] = useState(PAGE);
  const { data, error, isLoading, revalidate } = usePromise(
    (max: number) =>
      readMessages({
        conversationId: target.id,
        threadRootId: target.threadRootId,
        // `--before` leaves out the message itself, and IDs are millisecond timestamps.
        before: target.upTo ? String(Number(target.upTo) + 1) : undefined,
        limit: max,
      }),
    [limit],
  );
  // Without it, messages still show, only without the option to delete them.
  const { data: me } = useCachedPromise(getMe, [], { onError: () => {} });
  const { isDeleted, remove, undo } = useDeletions(revalidate);
  const messages = data?.filter((message) => !isDeleted(message.message_id));
  const undoAction = undo && (
    <Action
      title="Undo Last Deletion"
      icon={Icon.Undo}
      shortcut={{ modifiers: ["cmd"], key: "z" }}
      onAction={undo}
    />
  );
  const canLoadMore = data !== undefined && data.length >= limit && limit < MAX_MESSAGES;

  return (
    <List
      isLoading={isLoading}
      isShowingDetail={Boolean(messages?.length)}
      navigationTitle={target.name}
      searchBarPlaceholder={`Filter messages in ${target.name}`}
    >
      {error && !data ? <ErrorView error={error} onRetry={revalidate} /> : null}
      {messages?.length === 0 ? (
        <List.EmptyView
          icon={Icon.Bubble}
          title="No Messages"
          actions={undoAction && <ActionPanel>{undoAction}</ActionPanel>}
        />
      ) : null}
      {messages?.map((message) => {
        const summary = messageSummary(message);
        const root = message.thread_root_id ?? target.threadRootId ?? message.message_id;
        const isOwn = me && message.sender_id?.toLowerCase() === me.id.toLowerCase();
        return (
          <List.Item
            key={message.message_id}
            title={message.sender ?? "System"}
            subtitle={summary}
            keywords={summary.split(" ")}
            accessories={[{ text: shortDateTime(message.time) }]}
            detail={
              <List.Item.Detail
                markdown={`**${escapeMarkdown(message.sender ?? "System")}** · ${shortDateTime(message.time)}${message.edited_at ? " · edited" : ""}\n\n${messageMarkdown(message)}`}
              />
            }
            actions={
              <ActionPanel>
                <Action.Push
                  title={target.isChannel ? "Reply in Thread" : "Write Message"}
                  icon={Icon.Pencil}
                  target={
                    <ComposeForm
                      to={{ conversationId: target.id }}
                      name={target.name}
                      replyTo={
                        target.isChannel
                          ? { messageId: root, sender: message.sender, text: summary }
                          : undefined
                      }
                      onSent={revalidate}
                    />
                  }
                />
                {!target.isChannel && (
                  <Action.Push
                    title="Reply with Quote"
                    icon={Icon.Reply}
                    shortcut={{ modifiers: ["cmd", "opt"], key: "r" }}
                    target={
                      <ComposeForm
                        to={{ conversationId: target.id }}
                        name={target.name}
                        replyTo={{
                          messageId: message.message_id,
                          sender: message.sender,
                          text: summary,
                        }}
                        onSent={revalidate}
                      />
                    }
                  />
                )}
                <OpenInTeams
                  url={messageLink({
                    conversationId: target.id,
                    messageId: message.message_id,
                    isChannel: target.isChannel,
                    rootMessageId: root,
                  })}
                  shortcut={Keyboard.Shortcut.Common.Open}
                />
                <Action.CopyToClipboard
                  title="Copy Message"
                  content={message.text}
                  shortcut={Keyboard.Shortcut.Common.Copy}
                />
                {message.files
                  ?.filter((file) => isWebLink(file.link))
                  .map((file) => (
                    <Action.OpenInBrowser
                      key={file.link}
                      title={`Open ${file.name}`}
                      icon={Icon.Paperclip}
                      url={file.link}
                    />
                  ))}
                {isOwn && (
                  <Action
                    title="Delete Message"
                    icon={Icon.Trash}
                    style={Action.Style.Destructive}
                    shortcut={Keyboard.Shortcut.Common.Remove}
                    onAction={() =>
                      remove(
                        {
                          conversationId: target.id,
                          messageId: message.message_id,
                          threadRootId:
                            target.isChannel && root !== message.message_id ? root : undefined,
                        },
                        summary,
                      )
                    }
                  />
                )}
                {undoAction}
                {canLoadMore && (
                  <Action
                    title="Load Older Messages"
                    icon={Icon.Clock}
                    shortcut={{ modifiers: ["cmd"], key: "l" }}
                    onAction={() => setLimit((n) => Math.min(n + 50, MAX_MESSAGES))}
                  />
                )}
                <Action
                  title="Refresh"
                  icon={Icon.ArrowClockwise}
                  shortcut={Keyboard.Shortcut.Common.Refresh}
                  onAction={revalidate}
                />
                {!target.isChannel && (
                  <Action.CopyToClipboard title="Copy Chat Link" content={chatLink(target.id)} />
                )}
              </ActionPanel>
            }
          />
        );
      })}
    </List>
  );
}
