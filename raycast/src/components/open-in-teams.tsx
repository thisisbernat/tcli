import { Action, Icon, Keyboard } from "@raycast/api";
import { desktopLink } from "../lib/links";

export function OpenInTeams({
  url,
  title = "Open in Teams",
  shortcut,
}: {
  url: string;
  title?: string;
  shortcut?: Keyboard.Shortcut;
}) {
  return (
    <Action.OpenInBrowser
      title={title}
      icon={Icon.AppWindow}
      url={desktopLink(url)}
      shortcut={shortcut}
    />
  );
}
