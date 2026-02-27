// Shared types for the outlook-graph MCP server

export interface Email {
    id: string;
    subject: string;
    from: string;
    receivedAt: string;
    body: string;
    folder: string;
    isRead: boolean;
}

export interface FetchEmailsParams {
    folder?: string;
    limit?: number;
}

export interface CalendarEvent {
    id: string;
    subject: string;
    bodyPreview: string;
    start: { dateTime: string; timeZone: string };
    end: { dateTime: string; timeZone: string };
    organizer: { emailAddress: { name: string; address: string } };
    onlineMeeting: { joinUrl: string } | null;
}
