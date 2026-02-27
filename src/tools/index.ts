// Tool registry - exports all tool registration functions
import type { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { registerFetchEmails } from "./fetch-emails.js";
import { registerFetchEvents } from "./fetch-events.js";

// Register all tools with the server
export function registerAllTools(server: McpServer): void {
    registerFetchEmails(server);
    registerFetchEvents(server);
}
