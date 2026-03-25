#!/usr/bin/env node
import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";
import { z } from "zod";

const env = {
  graphTenantId: process.env.GRAPH_TENANT_ID || "",
  graphClientId: process.env.GRAPH_CLIENT_ID || "",
  graphClientSecret: process.env.GRAPH_CLIENT_SECRET || "",
  graphUserId: process.env.GRAPH_USER_ID || "",
  pipedriveApiToken: process.env.PIPEDRIVE_API_TOKEN || "",
  pipedriveBaseUrl: (process.env.PIPEDRIVE_BASE_URL || "https://api.pipedrive.com").replace(/\/$/, ""),
  followupActivityType: process.env.FOLLOWUP_ACTIVITY_TYPE || "followup",
  defaultActivityDuration: process.env.DEFAULT_ACTIVITY_DURATION || "00:15",
  outlookFolder: process.env.OUTLOOK_FOLDER || "SentItems",
};

function requireEnv(name, value) {
  if (!value) {
    throw new Error(`Missing required environment variable: ${name}`);
  }
}

async function getGraphToken() {
  requireEnv("GRAPH_TENANT_ID", env.graphTenantId);
  requireEnv("GRAPH_CLIENT_ID", env.graphClientId);
  requireEnv("GRAPH_CLIENT_SECRET", env.graphClientSecret);

  const body = new URLSearchParams({
    client_id: env.graphClientId,
    client_secret: env.graphClientSecret,
    scope: "https://graph.microsoft.com/.default",
    grant_type: "client_credentials",
  });

  const res = await fetch(`https://login.microsoftonline.com/${env.graphTenantId}/oauth2/v2.0/token`, {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body,
  });

  if (!res.ok) {
    throw new Error(`Graph token request failed: ${res.status} ${await res.text()}`);
  }

  const data = await res.json();
  return data.access_token;
}

async function graphGet(path) {
  requireEnv("GRAPH_USER_ID", env.graphUserId);
  const token = await getGraphToken();
  const res = await fetch(`https://graph.microsoft.com/v1.0${path}`, {
    headers: {
      Authorization: `Bearer ${token}`,
      Accept: "application/json",
    },
  });

  if (!res.ok) {
    throw new Error(`Graph GET ${path} failed: ${res.status} ${await res.text()}`);
  }

  return res.json();
}

async function pipedriveRequest(method, path, body) {
  requireEnv("PIPEDRIVE_API_TOKEN", env.pipedriveApiToken);
  const url = new URL(`${env.pipedriveBaseUrl}${path}`);
  url.searchParams.set("api_token", env.pipedriveApiToken);

  const res = await fetch(url, {
    method,
    headers: {
      "Content-Type": "application/json",
      Accept: "application/json",
    },
    body: body ? JSON.stringify(body) : undefined,
  });

  if (!res.ok) {
    throw new Error(`Pipedrive ${method} ${path} failed: ${res.status} ${await res.text()}`);
  }

  return res.json();
}

function stripHtml(html = "") {
  return html.replace(/<[^>]+>/g, " ").replace(/\s+/g, " ").trim();
}

function summarizeMessage(message) {
  return {
    id: message.id,
    subject: message.subject,
    sentDateTime: message.sentDateTime,
    conversationId: message.conversationId,
    webLink: message.webLink,
    from: message.from?.emailAddress?.address || null,
    to: (message.toRecipients || []).map((r) => r.emailAddress?.address).filter(Boolean),
    cc: (message.ccRecipients || []).map((r) => r.emailAddress?.address).filter(Boolean),
    bodyPreview: message.bodyPreview || stripHtml(message.body?.content || "").slice(0, 300),
  };
}

async function getMessage(messageId) {
  const query = [
    "$select=id,subject,from,toRecipients,ccRecipients,sentDateTime,bodyPreview,body,webLink,conversationId",
  ].join("&");
  return graphGet(`/users/${encodeURIComponent(env.graphUserId)}/messages/${encodeURIComponent(messageId)}?${query}`);
}

const server = new McpServer({
  name: "outlook-pipedrive-bridge",
  version: "0.1.0",
});

server.tool(
  "list_recent_sent_messages",
  "List recent sent Outlook messages for the configured user so an operator can decide what should be written back into the CRM.",
  {
    limit: z.number().int().min(1).max(50).optional().default(10),
  },
  async ({ limit }) => {
    const query = [
      `$top=${limit}`,
      "$orderby=sentDateTime desc",
      "$select=id,subject,from,toRecipients,ccRecipients,sentDateTime,bodyPreview,webLink,conversationId",
    ].join("&");
    const data = await graphGet(`/users/${encodeURIComponent(env.graphUserId)}/mailFolders/${encodeURIComponent(env.outlookFolder)}/messages?${query}`);
    const messages = (data.value || []).map(summarizeMessage);
    return {
      content: [{ type: "text", text: JSON.stringify({ count: messages.length, messages }, null, 2) }],
    };
  }
);

server.tool(
  "search_crm_people_by_email",
  "Search Pipedrive people by email address so Outlook follow-up context can be attached to the right CRM person.",
  {
    email: z.string().email(),
  },
  async ({ email }) => {
    const data = await pipedriveRequest("GET", `/v1/persons/search?term=${encodeURIComponent(email)}&fields=email&exact_match=true`, null);
    const people = (data.data?.items || []).map((item) => ({
      id: item.item?.id,
      name: item.item?.name,
      owner_id: item.item?.owner_id?.id || item.item?.owner_id || null,
      emails: item.item?.emails || [],
      organization: item.item?.org_name || null,
    }));
    return {
      content: [{ type: "text", text: JSON.stringify({ email, people }, null, 2) }],
    };
  }
);

server.tool(
  "create_crm_note_for_message",
  "Create a Pipedrive note from an Outlook message. Useful when the email already happened and the CRM still needs the context.",
  {
    messageId: z.string(),
    personId: z.number().int(),
    dealId: z.number().int().optional(),
  },
  async ({ messageId, personId, dealId }) => {
    const message = await getMessage(messageId);
    const summary = summarizeMessage(message);
    const bodyText = stripHtml(message.body?.content || "");
    const content = [
      `<p><strong>Outlook follow-up synced by MCP bridge</strong></p>`,
      `<p><strong>Subject:</strong> ${summary.subject || "(no subject)"}</p>`,
      `<p><strong>Sent:</strong> ${summary.sentDateTime || "unknown"}</p>`,
      `<p><strong>To:</strong> ${summary.to.join(", ") || "none"}</p>`,
      `<p><strong>Preview:</strong> ${summary.bodyPreview || ""}</p>`,
      `<p><strong>Message link:</strong> <a href="${summary.webLink || "#"}">${summary.webLink || "unavailable"}</a></p>`,
      `<hr />`,
      `<p>${bodyText.slice(0, 4000) || "No body captured."}</p>`,
    ].join("");

    const payload = {
      person_id: personId,
      content,
    };
    if (dealId) payload.deal_id = dealId;

    const data = await pipedriveRequest("POST", "/v1/notes", payload);
    return {
      content: [{ type: "text", text: JSON.stringify({ created: data.data, sourceMessage: summary }, null, 2) }],
    };
  }
);

server.tool(
  "create_followup_activity",
  "Create a Pipedrive follow-up activity after an Outlook thread or meeting so the next step becomes visible in the CRM.",
  {
    personId: z.number().int(),
    subject: z.string(),
    dueDate: z.string().describe("YYYY-MM-DD"),
    dealId: z.number().int().optional(),
    note: z.string().optional(),
  },
  async ({ personId, subject, dueDate, dealId, note }) => {
    const payload = {
      subject,
      type: env.followupActivityType,
      due_date: dueDate,
      duration: env.defaultActivityDuration,
      person_id: personId,
      note,
      done: 0,
    };
    if (dealId) payload.deal_id = dealId;

    const data = await pipedriveRequest("POST", "/v1/activities", payload);
    return {
      content: [{ type: "text", text: JSON.stringify({ created: data.data }, null, 2) }],
    };
  }
);

server.tool(
  "sync_recent_followups",
  "Best-effort bulk sync: read recent sent Outlook messages, match recipients to Pipedrive people by email, and create CRM notes for the matched threads.",
  {
    limit: z.number().int().min(1).max(25).optional().default(10),
    ownerName: z.string().optional(),
  },
  async ({ limit, ownerName }) => {
    const query = [
      `$top=${limit}`,
      "$orderby=sentDateTime desc",
      "$select=id,subject,from,toRecipients,ccRecipients,sentDateTime,bodyPreview,webLink,conversationId",
    ].join("&");
    const data = await graphGet(`/users/${encodeURIComponent(env.graphUserId)}/mailFolders/${encodeURIComponent(env.outlookFolder)}/messages?${query}`);
    const messages = (data.value || []).map(summarizeMessage);
    const results = [];

    for (const message of messages) {
      const recipient = message.to[0];
      if (!recipient) {
        results.push({ messageId: message.id, status: "skipped", reason: "no-recipient" });
        continue;
      }

      const people = await pipedriveRequest(
        "GET",
        `/v1/persons/search?term=${encodeURIComponent(recipient)}&fields=email&exact_match=true`,
        null
      );
      const match = (people.data?.items || [])
        .map((item) => item.item)
        .find((person) => !ownerName || String(person.owner_name || "").toLowerCase() === ownerName.toLowerCase());

      if (!match) {
        results.push({ messageId: message.id, email: recipient, status: "unmatched" });
        continue;
      }

      const noteResult = await pipedriveRequest("POST", "/v1/notes", {
        person_id: match.id,
        content: [
          `<p><strong>Outlook follow-up synced by MCP bridge</strong></p>`,
          `<p><strong>Subject:</strong> ${message.subject || "(no subject)"}</p>`,
          `<p><strong>Sent:</strong> ${message.sentDateTime || "unknown"}</p>`,
          `<p><strong>To:</strong> ${message.to.join(", ")}</p>`,
          `<p><strong>Preview:</strong> ${message.bodyPreview || ""}</p>`,
          `<p><strong>Message link:</strong> <a href="${message.webLink || "#"}">${message.webLink || "unavailable"}</a></p>`,
        ].join(""),
      });

      results.push({
        messageId: message.id,
        email: recipient,
        personId: match.id,
        personName: match.name,
        noteId: noteResult.data?.id,
        status: "synced",
      });
    }

    return {
      content: [{ type: "text", text: JSON.stringify({ attempted: messages.length, results }, null, 2) }],
    };
  }
);

const transport = new StdioServerTransport();
await server.connect(transport);
