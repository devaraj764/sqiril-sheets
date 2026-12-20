// A tiny way to write an app: give a name, a version and a list of tools; this speaks MCP over stdin/stdout, which is how Sqiril runs apps.
// Each tool: { name, description, inputSchema (JSON schema), readOnly, run(args) -> string }. A thrown Error becomes the tool's error text.
import { Server } from '@modelcontextprotocol/sdk/server/index.js';
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js';
import { CallToolRequestSchema, ListToolsRequestSchema } from '@modelcontextprotocol/sdk/types.js';

export async function serveApp({ name, version, tools }) {
  const server = new Server({ name, version }, { capabilities: { tools: {} } });
  server.setRequestHandler(ListToolsRequestSchema, async () => ({
    tools: tools.map((t) => ({ name: t.name, description: t.description, inputSchema: t.inputSchema, annotations: { readOnlyHint: !!t.readOnly, destructiveHint: !t.readOnly && !!t.destructive } })),
  }));
  server.setRequestHandler(CallToolRequestSchema, async (req) => {
    const t = tools.find((x) => x.name === req.params.name);
    if (!t) return { isError: true, content: [{ type: 'text', text: `No tool called ${req.params.name}.` }] };
    try { return { content: [{ type: 'text', text: String(await t.run(req.params.arguments && typeof req.params.arguments === 'object' ? req.params.arguments : {})) }] }; }
    catch (e) { return { isError: true, content: [{ type: 'text', text: String(e?.message || e).slice(0, 2000) }] }; }
  });
  await server.connect(new StdioServerTransport());
}
