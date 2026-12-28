import { Alert, confirmAlert, showToast, Toast } from "@raycast/api";
import { useRef, useState } from "react";
import { TeamsError } from "../lib/errors";
import { deleteMessage, undeleteMessage, type MessageRef } from "../lib/teams";

/** Deletes messages after asking, and can bring them back while the conversation stays open. */
export function useDeletions(onChange: () => void) {
  const [deleted, setDeleted] = useState<MessageRef[]>([]);
  const busy = useRef(false);

  async function change(
    titles: { doing: string; done: string; failed: string },
    action: () => Promise<void>,
  ): Promise<Toast | undefined> {
    if (busy.current) return;
    busy.current = true;
    const toast = await showToast({ style: Toast.Style.Animated, title: titles.doing });
    try {
      await action();
      toast.style = Toast.Style.Success;
      toast.title = titles.done;
      return toast;
    } catch (error) {
      toast.style = Toast.Style.Failure;
      if (error instanceof TeamsError && error.code === "timeout") {
        toast.title = "No answer from Teams";
        toast.message = "Check the conversation before trying again";
      } else {
        toast.title = titles.failed;
        toast.message = error instanceof Error ? error.message : String(error);
      }
    } finally {
      busy.current = false;
      onChange();
    }
  }

  async function restore(ref: MessageRef) {
    await change(
      { doing: "Restoring…", done: "Message restored", failed: "Message not restored" },
      async () => {
        await undeleteMessage(ref);
        setDeleted((refs) => refs.filter((r) => r.messageId !== ref.messageId));
      },
    );
  }

  async function remove(ref: MessageRef, summary: string) {
    const confirmed = await confirmAlert({
      title: "Delete this message for everyone?",
      message: summary.length > 200 ? `${summary.slice(0, 199)}…` : summary,
      primaryAction: { title: "Delete", style: Alert.ActionStyle.Destructive },
    });
    if (!confirmed) return;
    const toast = await change(
      { doing: "Deleting…", done: "Message deleted", failed: "Message not deleted" },
      async () => {
        await deleteMessage(ref);
        setDeleted((refs) => [...refs, ref]);
      },
    );
    if (toast) toast.primaryAction = { title: "Undo", onAction: () => restore(ref) };
  }

  const last = deleted.at(-1);
  return {
    isDeleted: (messageId: string) => deleted.some((r) => r.messageId === messageId),
    remove,
    undo: last && (() => restore(last)),
  };
}
