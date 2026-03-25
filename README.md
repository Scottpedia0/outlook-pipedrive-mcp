# Outlook -> Pipedrive AI Connector

Public-safe example of a common pilot install: take Outlook follow-up activity and sync it into a CRM so the operator is no longer the manual relay between inbox and pipeline.

Paste this into Codex or Claude Code, add your Outlook and Pipedrive credentials, and it can start logging sent follow-ups into your CRM.

If you want the shortest path, use the copyable prompt in [`INSTALL_WITH_CODEX.md`](./INSTALL_WITH_CODEX.md).

What this connector already does:

- reads sent mail and recent message context from Microsoft Graph
- searches Pipedrive people by recipient email
- creates notes and follow-up activities in Pipedrive
- exposes the whole flow as callable tools so an AI operator can run it directly

## Why this exists

In proposal ops, sales ops, recruiting, and founder workflows, the same leak shows up over and over:

1. an important email gets sent
2. the next step is obvious to the human
3. the CRM does not get updated
4. the operator becomes the bridge between the inbox and pipeline

This connector removes that bridge.

## What the AI can do

- `list_recent_sent_messages(limit)`
- `search_crm_people_by_email(email)`
- `create_crm_note_for_message(messageId, personId, dealId?)`
- `create_followup_activity(personId, subject, dueDate, dealId?)`
- `sync_recent_followups(limit, ownerName?)`

## Credentials to add

```bash
export GRAPH_TENANT_ID="your-tenant-id"
export GRAPH_CLIENT_ID="your-client-id"
export GRAPH_CLIENT_SECRET="your-client-secret"
export GRAPH_USER_ID="operator@company.com"

export PIPEDRIVE_API_TOKEN="your-pipedrive-api-token"
export PIPEDRIVE_BASE_URL="https://api.pipedrive.com"
```

Optional:

```bash
export FOLLOWUP_ACTIVITY_TYPE="followup"
export DEFAULT_ACTIVITY_DURATION="00:15"
export OUTLOOK_FOLDER="SentItems"
```

## One-time setup

```bash
npm install
npm run check
npm start
```

What was already checked in this starter:

- `npm install`
- `npm run check`

Those checks confirm the package runs and the connector entrypoint parses cleanly. Live Graph and Pipedrive calls still require customer credentials.

## Paste this into Codex or Claude Code

```json
{
  "mcpServers": {
    "outlook-pipedrive": {
      "command": "node",
      "args": [
        "/absolute/path/to/outlook-pipedrive-mcp/server.mjs"
      ],
      "env": {
        "GRAPH_TENANT_ID": "your-tenant-id",
        "GRAPH_CLIENT_ID": "your-client-id",
        "GRAPH_CLIENT_SECRET": "your-client-secret",
        "GRAPH_USER_ID": "operator@company.com",
        "PIPEDRIVE_API_TOKEN": "your-pipedrive-api-token",
        "PIPEDRIVE_BASE_URL": "https://api.pipedrive.com"
      }
    }
  }
}
```

## What to ask it

1. Show the last 10 sent follow-ups:

```text
Use `list_recent_sent_messages` with `limit=10`.
```

2. Log one sent email to the right CRM person and create a follow-up:

```text
1. Use `search_crm_people_by_email` with the recipient email.
2. Use `create_crm_note_for_message` with the Graph message id and the Pipedrive person id.
3. Use `create_followup_activity` with a due date and a clean next-step summary.
```

3. Bulk sync recent follow-ups:

```text
Use `sync_recent_followups(limit=15, ownerName="Proposal Ops")`.
```

## What success looks like

See the included sample response:

- [`sample-sync-output.json`](./sample-sync-output.json)

This shows the shape of a recent-followup sync run: matched emails create CRM notes; unmatched emails are left visible for manual review instead of being silently dropped.

## Notes

- This example uses app-only Microsoft Graph auth via client credentials.
- For public safety, the connector writes notes and activities only. It does not send email, modify deals, or delete records.
- This is a real starter implementation, not placeholder documentation.
