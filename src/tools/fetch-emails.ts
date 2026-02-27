import { z } from "zod";
import type { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import type { Email } from "../types.js";
import {
    Client,
    AuthenticationProvider,
} from "@microsoft/microsoft-graph-client";
import "dotenv/config";

// Environment variables schema
const envSchema = z.object({
    GRAPH_ACCESS_TOKEN: z.string().min(1, "GRAPH_ACCESS_TOKEN is required"),
});

class StaticTokenAuthProvider implements AuthenticationProvider {
    public async getAccessToken(): Promise<string> {
        return env.GRAPH_ACCESS_TOKEN;
    }
}

// Parse and validate environment variables
const env = envSchema.parse(process.env);

const clientOptions = {
    authProvider: new StaticTokenAuthProvider(),
};

const graphClient = Client.initWithMiddleware(clientOptions);

// Schema for the tool parameters
export const fetchEmailsSchema = z.object({
    folder: z
        .string()
        .optional()
        .describe("Folder to fetch from (default: Inbox)"),
    limit: z.number().optional().describe("Max emails to return (default: 25)"),
});

// Schema for fetch important emails
export const fetchImportantEmailsSchema = z.object({
    limit: z.number().optional().describe("Max emails to return (default: 25)"),
});

// Schema for fetch emails from folder
export const fetchEmailsFromFolderSchema = z.object({
    folderId: z.string().describe("The mail folder ID to fetch emails from"),
    limit: z.number().optional().describe("Max emails to return (default: 25)"),
});

// Schema for fetch @mentioned emails
export const fetchMentionedEmailsSchema = z.object({
    since: z
        .string()
        .describe(
            "ISO 8601 date-time to filter emails received after (e.g. 2026-02-24T10:00:00Z)",
        ),
    limit: z.number().optional().describe("Max emails to return (default: 25)"),
});

// Shared helper to fetch unread emails from any folder
async function fetchUnreadEmails(options: {
    folderId: string;
    limit: number;
    filter: string;
}) {
    const { folderId, limit, filter } = options;

    try {
        const response = await graphClient
            .api(`/me/mailFolders/${folderId}/messages`)
            .filter("isRead eq false")
            .orderby("receivedDateTime desc")
            .top(limit)
            .select("id,subject,sender,receivedDateTime,isRead,bodyPreview")
            .get();

        const emails: Email[] = response.value.map((msg: any) => ({
            id: msg.id,
            subject: msg.subject,
            from: msg.sender?.emailAddress?.address || "unknown",
            receivedAt: msg.receivedDateTime,
            body: msg.bodyPreview,
            folder: folderId,
            isRead: msg.isRead,
        }));

        return {
            content: [
                {
                    type: "text" as const,
                    text: JSON.stringify(
                        { emails, folderId, filter, count: emails.length },
                        null,
                        2,
                    ),
                },
            ],
        };
    } catch (error) {
        return {
            content: [
                {
                    type: "text" as const,
                    text: JSON.stringify({
                        error:
                            error instanceof Error
                                ? error.message
                                : `Failed to fetch emails from folder ${folderId}`,
                    }),
                },
            ],
        };
    }
}

async function fetchImportantEmailsHandler(params: { limit?: number }) {
    return fetchUnreadEmails({
        folderId: "inbox",
        limit: params.limit ?? 25,
        filter: "importance eq 'high'",
    });
}

async function fetchEmailsFromFolderHandler(params: {
    folderId: string;
    limit?: number;
}) {
    return fetchUnreadEmails({
        folderId: params.folderId,
        limit: params.limit ?? 25,
        filter: "isRead eq false",
    });
}

async function fetchMentionedEmailsHandler(params: {
    since: string;
    limit?: number;
}) {
    const { since, limit = 25 } = params;
    const filter = `receivedDateTime ge ${since} and mentionsPreview/isMentioned eq true and isRead eq false`;

    try {
        const response = await graphClient
            .api("/me/messages")
            .version("beta")
            .filter(filter)
            .orderby("receivedDateTime desc")
            .top(limit)
            .select("subject,sender,receivedDateTime,bodyPreview")
            .get();

        const emails: Email[] = response.value.map((msg: any) => ({
            id: msg.id,
            subject: msg.subject,
            from: msg.sender?.emailAddress?.address || "unknown",
            receivedAt: msg.receivedDateTime,
            body: msg.bodyPreview,
            folder: "mentioned",
            isRead: false,
        }));

        return {
            content: [
                {
                    type: "text" as const,
                    text: JSON.stringify(
                        { emails, filter, count: emails.length },
                        null,
                        2,
                    ),
                },
            ],
        };
    } catch (error) {
        return {
            content: [
                {
                    type: "text" as const,
                    text: JSON.stringify({
                        error:
                            error instanceof Error
                                ? error.message
                                : "Failed to fetch @mentioned emails",
                    }),
                },
            ],
        };
    }
}

// AAMkADIyMjYyZThjLWYzMjItNGYxNS05ZjUyLWRlMjRkZGVjZTg4ZgAuAAAAAABTCdXi10q3RbpU9l5OfeXjAQC-_lEiZlB7RoD8Kh24TkPvAAkS1D-4AAA=

// Register the tool with the server
export function registerFetchEmails(server: McpServer): void {
    server.registerTool(
        "fetch-important-emails",
        {
            description:
                "Fetches high importance/priority emails from Outlook. Calls Microsoft Graph API: /me/messages?$filter=importance eq 'high'",
            inputSchema: fetchImportantEmailsSchema,
        },
        fetchImportantEmailsHandler,
    );

    server.registerTool(
        "fetch-emails-from-folder",
        {
            description:
                "Fetches unread emails from a specific Outlook mail folder by folder ID. Calls Microsoft Graph API: /me/mailFolders/{folderId}/messages with filter isRead eq false, ordered by receivedDateTime desc.",
            inputSchema: fetchEmailsFromFolderSchema,
        },
        fetchEmailsFromFolderHandler,
    );

    server.registerTool(
        "fetch-mentioned-emails",
        {
            description:
                "Fetches unread emails where you are @mentioned. Uses Microsoft Graph beta API: /me/messages with filter mentionsPreview/isMentioned eq true, ordered by receivedDateTime desc.",
            inputSchema: fetchMentionedEmailsSchema,
        },
        fetchMentionedEmailsHandler,
    );
}
