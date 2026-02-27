import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";
import { registerAllTools } from "./tools/index.js";

// Create MCP server
const server = new McpServer({
    name: "outlook-graph",
    version: "1.0.0",
});

// Register all tools
registerAllTools(server);

// Start server
async function main() {
    const transport = new StdioServerTransport();
    await server.connect(transport);
    console.error("Outlook Graph MCP server running on stdio");
}

main().catch(console.error);

main().catch(console.error);
