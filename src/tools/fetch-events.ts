import { z } from "zod";
import type { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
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

const env = envSchema.parse(process.env);

const clientOptions = {
    authProvider: new StaticTokenAuthProvider(),
};

const graphClient = Client.initWithMiddleware(clientOptions);

// Schema for the tool parameters
export const fetchEventsSchema = z.object({
    startDateTime: z
        .string()
        .describe(
            "Start date-time in ISO 8601 format with timezone offset (e.g. 2026-02-26T00:00:00-08:00)",
        ),
    endDateTime: z
        .string()
        .describe(
            "End date-time in ISO 8601 format with timezone offset (e.g. 2026-02-26T23:00:00-08:00)",
        ),
});

export interface CalendarEvent {
    id: string;
    subject: string;
    bodyPreview: string;
    start: { dateTime: string; timeZone: string };
    end: { dateTime: string; timeZone: string };
    organizer: { emailAddress: { name: string; address: string } };
    onlineMeeting: { joinUrl: string } | null;
}

// Fetch calendar events from Graph API using calendarView
async function fetchEventsHandler(params: {
    startDateTime: string;
    endDateTime: string;
}) {
    const { startDateTime, endDateTime } = params;

    try {
        const response = await graphClient
            .api("/me/calendar/calendarView")
            .query({
                startDateTime,
                endDateTime,
            })
            .select("id,subject,bodyPreview,start,end,organizer,onlineMeeting")
            .version("beta")
            .get();

        const events: CalendarEvent[] = response.value.map((evt: any) => ({
            id: evt.id,
            subject: evt.subject,
            bodyPreview: evt.bodyPreview,
            start: evt.start,
            end: evt.end,
            organizer: evt.organizer,
            onlineMeeting: evt.onlineMeeting ?? null,
        }));

        return {
            content: [
                {
                    type: "text" as const,
                    text: JSON.stringify(
                        {
                            events,
                            startDateTime,
                            endDateTime,
                            count: events.length,
                        },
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
                                : "Failed to fetch calendar events",
                    }),
                },
            ],
        };
    }
}

// Register the tool with the server
export function registerFetchEvents(server: McpServer): void {
    server.registerTool(
        "fetch-events",
        {
            description:
                "Fetches calendar events for a given date range from Outlook. Calls Microsoft Graph API: /me/calendar/calendarView",
            inputSchema: fetchEventsSchema,
        },
        fetchEventsHandler,
    );
}
