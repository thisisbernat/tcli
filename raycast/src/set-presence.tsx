import {
  Action,
  ActionPanel,
  Color,
  Form,
  Icon,
  List,
  PopToRootType,
  showHUD,
  showToast,
  Toast,
} from "@raycast/api";
import { FormValidation, showFailureToast, useCachedPromise, useForm } from "@raycast/utils";
import { ErrorView } from "./components/error-view";
import { clearPresence, getPresence, setPresence } from "./lib/teams";
import { EXPIRY_OPTIONS, expiresArg, shortDateTime } from "./lib/time";
import type { Presence } from "./lib/types";

const STATES = [
  {
    arg: "available",
    wire: "Available",
    title: "Available",
    icon: Icon.CheckCircle,
    color: Color.Green,
  },
  { arg: "busy", wire: "Busy", title: "Busy", icon: Icon.CircleFilled, color: Color.Red },
  {
    arg: "dnd",
    wire: "DoNotDisturb",
    title: "Do Not Disturb",
    icon: Icon.MinusCircle,
    color: Color.Red,
  },
  {
    arg: "brb",
    wire: "BeRightBack",
    title: "Be Right Back",
    icon: Icon.Clock,
    color: Color.Yellow,
  },
  { arg: "away", wire: "Away", title: "Appear Away", icon: Icon.Clock, color: Color.Yellow },
  {
    arg: "offline",
    wire: "Offline",
    title: "Appear Offline",
    icon: Icon.XMarkCircle,
    color: Color.SecondaryText,
  },
];

async function apply(title: string, done: string, change: () => Promise<Presence>) {
  await showToast({ style: Toast.Style.Animated, title });
  try {
    await change();
    await showHUD(done, { clearRootSearch: true, popToRootType: PopToRootType.Immediate });
  } catch (error) {
    await showFailureToast(error, { title: "Presence not changed" });
  }
}

function StatusMessageForm({ current }: { current?: string }) {
  const { handleSubmit, itemProps } = useForm<{ message: string; state: string; expires: string }>({
    initialValues: { message: current ?? "", state: "", expires: "" },
    validation: { message: FormValidation.Required },
    onSubmit: ({ message, state, expires }) =>
      apply("Setting status message…", "Status message set", () =>
        setPresence({ message, state: state || undefined, expires: expiresArg(expires) }),
      ),
  });
  return (
    <Form
      navigationTitle="Set Status Message"
      actions={
        <ActionPanel>
          <Action.SubmitForm title="Set Status Message" icon={Icon.Check} onSubmit={handleSubmit} />
        </ActionPanel>
      }
    >
      <Form.TextArea {...itemProps.message} title="Message" placeholder="What are you up to?" />
      <Form.Dropdown {...itemProps.state} title="Presence">
        <Form.Dropdown.Item value="" title="Leave as It Is" />
        {STATES.map((state) => (
          <Form.Dropdown.Item
            key={state.arg}
            value={state.arg}
            title={state.title}
            icon={{ source: state.icon, tintColor: state.color }}
          />
        ))}
      </Form.Dropdown>
      <Form.Dropdown {...itemProps.expires} title="Clear After">
        <Form.Dropdown.Item value="" title="Never" />
        {EXPIRY_OPTIONS.map((option) => (
          <Form.Dropdown.Item key={option.value} value={option.value} title={option.title} />
        ))}
      </Form.Dropdown>
    </Form>
  );
}

function until(iso?: string): string {
  return iso ? ` until ${shortDateTime(iso)}` : "";
}

export default function Command() {
  const { data, error, isLoading, revalidate } = useCachedPromise(getPresence);
  const manual = data?.manual_state;
  const note = data?.status_message;

  if (error && !data) {
    return (
      <List>
        <ErrorView error={error} onRetry={revalidate} />
      </List>
    );
  }

  return (
    <List isLoading={isLoading} searchBarPlaceholder="Set your Teams presence">
      <List.Section title="Presence">
        {STATES.map((state) => {
          const isCurrent = data?.availability === state.wire;
          const isManual = manual?.availability === state.wire;
          return (
            <List.Item
              key={state.arg}
              title={state.title}
              icon={{ source: state.icon, tintColor: state.color }}
              accessories={[
                ...(isManual ? [{ text: `Set by you${until(manual?.expires_at)}` }] : []),
                ...(isCurrent ? [{ icon: Icon.Checkmark, tooltip: "What others see now" }] : []),
              ]}
              actions={
                <ActionPanel>
                  <Action
                    title={`Set ${state.title}`}
                    icon={state.icon}
                    onAction={() =>
                      apply("Setting presence…", `Teams: ${state.title}`, () =>
                        setPresence({ state: state.arg }),
                      )
                    }
                  />
                  <ActionPanel.Submenu
                    title="Set for…"
                    icon={Icon.Clock}
                    shortcut={{ modifiers: ["cmd"], key: "t" }}
                  >
                    {EXPIRY_OPTIONS.map((option) => (
                      <Action
                        key={option.value}
                        title={option.title}
                        onAction={() =>
                          apply(
                            "Setting presence…",
                            `Teams: ${state.title} (${option.title.toLowerCase()})`,
                            () =>
                              setPresence({ state: state.arg, expires: expiresArg(option.value) }),
                          )
                        }
                      />
                    ))}
                  </ActionPanel.Submenu>
                </ActionPanel>
              }
            />
          );
        })}
        {manual && (
          <List.Item
            title="Back to Automatic"
            subtitle="Let Teams follow your activity and calendar"
            icon={Icon.RotateAntiClockwise}
            actions={
              <ActionPanel>
                <Action
                  title="Back to Automatic"
                  icon={Icon.RotateAntiClockwise}
                  onAction={() =>
                    apply("Resetting presence…", "Teams: automatic", () => clearPresence("state"))
                  }
                />
              </ActionPanel>
            }
          />
        )}
      </List.Section>
      <List.Section title="Status Message">
        <List.Item
          title={note ? note.text : "Set Status Message…"}
          icon={Icon.SpeechBubble}
          accessories={note?.expires_at ? [{ text: until(note.expires_at).trim() }] : []}
          actions={
            <ActionPanel>
              <Action.Push
                title={note ? "Edit Status Message" : "Set Status Message"}
                icon={Icon.Pencil}
                target={<StatusMessageForm current={note?.text} />}
              />
              {note && (
                <Action
                  title="Clear Status Message"
                  icon={Icon.Trash}
                  shortcut={{ modifiers: ["ctrl"], key: "x" }}
                  onAction={() =>
                    apply("Clearing status message…", "Status message cleared", () =>
                      clearPresence("message"),
                    )
                  }
                />
              )}
            </ActionPanel>
          }
        />
      </List.Section>
    </List>
  );
}
