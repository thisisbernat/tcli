import { Action, ActionPanel, Icon, List, openExtensionPreferences, showToast } from "@raycast/api";
import { showFailureToast } from "@raycast/utils";
import { TeamsError } from "../lib/errors";
import { startSignIn } from "../lib/teams";

const INSTALL_COMMAND = "brew install thisisbernat/tap/teams-cli";

async function signIn() {
  try {
    startSignIn();
    await showToast({
      title: "Sign in to Teams in the browser window",
      message: "Then try again here",
    });
  } catch (error) {
    await showFailureToast(error, { title: "Could not start the sign-in" });
  }
}

export function ErrorView({ error, onRetry }: { error: Error; onRetry: () => void }) {
  const code = error instanceof TeamsError ? error.code : "error";
  const retry = <Action title="Try Again" icon={Icon.ArrowClockwise} onAction={onRetry} />;

  if (code === "auth_required") {
    return (
      <List.EmptyView
        icon={Icon.Person}
        title="Sign in to Teams"
        description="teams-cli is not signed in, or its session expired. Signing in opens a browser window."
        actions={
          <ActionPanel>
            <Action title="Sign in" icon={Icon.Person} onAction={signIn} />
            {retry}
          </ActionPanel>
        }
      />
    );
  }
  if (code === "not_installed") {
    return (
      <List.EmptyView
        icon={Icon.Terminal}
        title="teams-cli Not Found"
        description={`${error.message}. Install it with: ${INSTALL_COMMAND}`}
        actions={
          <ActionPanel>
            <Action.CopyToClipboard title="Copy Install Command" content={INSTALL_COMMAND} />
            <Action
              title="Open Extension Preferences"
              icon={Icon.Gear}
              onAction={openExtensionPreferences}
            />
            {retry}
          </ActionPanel>
        }
      />
    );
  }
  return (
    <List.EmptyView
      icon={Icon.Warning}
      title="Teams Request Failed"
      description={error.message}
      actions={
        <ActionPanel>
          {retry}
          <Action.CopyToClipboard title="Copy Error" content={error.message} />
        </ActionPanel>
      }
    />
  );
}
