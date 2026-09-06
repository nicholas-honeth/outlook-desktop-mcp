"""Opt-in gate for the actions that put a message in front of another person.

An MCP client driving this server is often an LLM agent. Everything else this
server does is recoverable — a wrongly filed mail can be moved back, a wrongly
created appointment deleted. Sending is not: once a message has left the
mailbox it cannot be recalled, and the mistake is visible to someone else.

So every outbound action in this server routes through `sending_allowed()`:

  * `send_email` / `reply_email`     — not registered as tools at all
  * `create_meeting`                 — saves the meeting, invitations unsent
  * `delete_event` (organized meeting), `respond_to_meeting`
                                     — refused, with an explanation

Not registering the send tools is deliberate and is the stronger half of this.
A tool that refuses at call time still advertises itself in the tool list, and
an agent that has been talked into sending mail — by a crafted email body it
just read, say — will still try. A tool that was never registered cannot be
called, and the capability is not in the model's context to be argued about.

The safe counterparts are always available: `create_draft` and `reply_draft`
write the message to the Drafts folder, where the user reads it and presses
Send. Agents keep the useful 95% of the workflow; the irreversible step stays
with the human.

Sending is enabled by setting OUTLOOK_MCP_ALLOW_SEND to 1/true/yes/on in the
environment of the MCP server process, e.g. in the client's server config:

    "outlook-desktop": {
      "command": "outlook-desktop-mcp",
      "env": {"OUTLOOK_MCP_ALLOW_SEND": "1"}
    }

The default is off, so a server installed without a deliberate decision cannot
mail anybody.
"""
import os

ALLOW_SEND_ENV = "OUTLOOK_MCP_ALLOW_SEND"

_TRUTHY = {"1", "true", "yes", "on"}


def sending_allowed() -> bool:
    """True when outbound sending has been explicitly enabled."""
    return os.environ.get(ALLOW_SEND_ENV, "").strip().lower() in _TRUTHY


def sending_disabled_message(action: str) -> str:
    """Uniform explanation for an outbound action that is gated off."""
    return (
        f"Refused: {action} would send a message on the user's behalf, and "
        f"outbound sending is disabled on this server. Do it from Outlook "
        f"directly, or set {ALLOW_SEND_ENV}=1 in the MCP server's environment "
        f"and restart it."
    )
