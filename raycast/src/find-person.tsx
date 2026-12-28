import { Action, ActionPanel, Icon, Keyboard, List } from "@raycast/api";
import { usePromise } from "@raycast/utils";
import { useRef, useState } from "react";
import { ComposeForm } from "./components/compose-form";
import { ErrorView } from "./components/error-view";
import { OpenInTeams } from "./components/open-in-teams";
import { TeamsError } from "./lib/errors";
import { personChatLink } from "./lib/links";
import { presenceIcon } from "./lib/presence";
import { getPeoplePresence, searchPeople } from "./lib/teams";
import { activityLabel, oneLine } from "./lib/text";

const MIN_QUERY = 2;

export default function Command() {
  const [searchText, setSearchText] = useState("");
  const query = searchText.trim();
  const ready = query.length >= MIN_QUERY;
  const abortable = useRef<AbortController>(null);
  const search = usePromise(
    (text: string) => searchPeople(text, abortable.current?.signal),
    [query],
    { execute: ready, abortable },
  );
  const people = ready ? search.data : undefined;

  const ids = people?.map((person) => person.user_id).join(" ") ?? "";
  const presence = usePromise((list: string) => getPeoplePresence(list.split(" ")), [ids], {
    execute: ids !== "",
    onError: () => {},
  });
  const presenceById = new Map(presence.data?.map((p) => [p.user, p]));

  // People are still worth showing without their presence, but a teams-cli too old to look it up
  // is also too old to write to them.
  const outdated =
    presence.error instanceof TeamsError && presence.error.code === "outdated"
      ? presence.error
      : undefined;
  const error = ready ? (search.error ?? outdated) : undefined;

  function retry() {
    search.revalidate();
    if (ids) presence.revalidate();
  }

  return (
    <List
      isLoading={ready && (search.isLoading || presence.isLoading)}
      onSearchTextChange={setSearchText}
      searchBarPlaceholder="Search people by name or email"
      throttle
    >
      {error ? (
        <ErrorView error={error} onRetry={retry} />
      ) : (
        <List.EmptyView
          icon={Icon.PersonLines}
          title={!ready ? "Find a Person" : search.isLoading ? "Searching…" : "No People Found"}
        />
      )}
      {!error &&
        people?.map((person) => {
          const now = presenceById.get(person.user_id);
          const email = person.emails[0];
          const note = now?.status_message && oneLine(now.status_message.text);
          return (
            <List.Item
              key={person.user_id}
              title={person.display_name}
              subtitle={person.job_title ?? person.department ?? email}
              icon={presenceIcon(now?.availability)}
              accessories={[
                ...(note ? [{ icon: Icon.SpeechBubble, tooltip: note }] : []),
                ...(now?.out_of_office ? [{ tag: "Out of office" }] : []),
                ...(now ? [{ text: activityLabel(now.activity) }] : []),
              ]}
              actions={
                <ActionPanel>
                  <Action.Push
                    title="Write Message"
                    icon={Icon.Pencil}
                    target={
                      <ComposeForm to={{ userId: person.user_id }} name={person.display_name} />
                    }
                  />
                  {email && (
                    <>
                      <OpenInTeams title="Open Chat in Teams" url={personChatLink(email)} />
                      <Action.CopyToClipboard
                        title="Copy Email"
                        content={email}
                        shortcut={Keyboard.Shortcut.Common.Copy}
                      />
                    </>
                  )}
                  <Action
                    title="Refresh"
                    icon={Icon.ArrowClockwise}
                    shortcut={Keyboard.Shortcut.Common.Refresh}
                    onAction={retry}
                  />
                </ActionPanel>
              }
            />
          );
        })}
    </List>
  );
}
