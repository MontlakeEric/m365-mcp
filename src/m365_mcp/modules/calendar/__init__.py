"""Outlook calendar tools (phase 1)."""

# Calendars.ReadWrite covers reading, creating and updating events, including
# invitations. MailboxSettings.Read is for the category list.
SCOPES = ("Calendars.ReadWrite", "MailboxSettings.Read")
