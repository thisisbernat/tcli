import { Action, ActionPanel, Form, Icon, showToast, Toast, useNavigation } from "@raycast/api";
import { FormValidation, useForm } from "@raycast/utils";
import { useRef } from "react";
import { TeamsError } from "../lib/errors";
import { sendMessage } from "../lib/teams";
import { oneLine } from "../lib/text";

export interface ReplyTarget {
  messageId: string;
  sender?: string;
  text: string;
}

export function ComposeForm(props: {
  conversationId: string;
  conversationName: string;
  replyTo?: ReplyTarget;
  onSent?: () => void;
}) {
  const { pop } = useNavigation();
  const sending = useRef(false);
  const { handleSubmit, itemProps } = useForm<{ text: string }>({
    validation: { text: FormValidation.Required },
    async onSubmit({ text }) {
      // A second ⌘⏎ while the first is in flight would post the message twice.
      if (sending.current) return;
      sending.current = true;
      const toast = await showToast({ style: Toast.Style.Animated, title: "Sending…" });
      try {
        await sendMessage({
          conversationId: props.conversationId,
          text,
          replyTo: props.replyTo?.messageId,
        });
        toast.style = Toast.Style.Success;
        toast.title = "Message sent";
        toast.message = props.conversationName;
        props.onSent?.();
        pop();
      } catch (error) {
        toast.style = Toast.Style.Failure;
        if (error instanceof TeamsError && error.code === "timeout") {
          toast.title = "No answer from Teams";
          toast.message = "It may have been sent: check the chat before trying again";
        } else {
          toast.title = "Message not sent";
          toast.message = error instanceof Error ? error.message : String(error);
        }
      } finally {
        sending.current = false;
      }
    },
  });

  return (
    <Form
      navigationTitle={`Message to ${props.conversationName}`}
      actions={
        <ActionPanel>
          <Action.SubmitForm title="Send Message" icon={Icon.Airplane} onSubmit={handleSubmit} />
        </ActionPanel>
      }
    >
      <Form.Description title="To" text={props.conversationName} />
      {props.replyTo && (
        <Form.Description
          title="Replying to"
          text={`${props.replyTo.sender ?? "Unknown"}: ${oneLine(props.replyTo.text).slice(0, 200)}`}
        />
      )}
      <Form.TextArea
        {...itemProps.text}
        title="Message"
        placeholder="Markdown works. In a chat, @Full Name mentions that person."
      />
    </Form>
  );
}
