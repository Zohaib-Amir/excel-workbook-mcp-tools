import { Client, StreamableHTTPClientTransport } from '@modelcontextprotocol/client';
import { McpServer, createMcpHandler } from '@modelcontextprotocol/server';
import { registerReadTools } from './tools/read.js';
import { registerWriteTools, type ProposalStore } from './tools/write.js';
import type { WorkbookPort } from './workbook/port.js';

export function createWorkbookServer(port: WorkbookPort, proposals: ProposalStore) {
  const server = new McpServer({ name: 'excel-workbook-mcp-tools', version: '0.1.0' });
  registerReadTools(server, port);
  registerWriteTools(server, port, proposals);
  return server;
}

/** createMcpHandler builds a fresh server for every request, so pending proposals are kept out here. */
export function createWorkbookHandler(port: WorkbookPort) {
  const proposals: ProposalStore = new Map();
  return createMcpHandler(() => createWorkbookServer(port, proposals));
}

/**
 * A real MCP client talking to the handler without a socket: the client's Streamable HTTP
 * transport is given the handler's web-standard fetch. Used by the demo, the bench and the tests.
 */
export async function connectInProcess(port: WorkbookPort) {
  const handler = createWorkbookHandler(port);
  const client = new Client({ name: 'in-process-client', version: '0.1.0' }, { versionNegotiation: { mode: 'auto' } });
  const fetch = (url: string | URL, init?: RequestInit) => handler.fetch(new Request(url, init));
  await client.connect(new StreamableHTTPClientTransport(new URL('http://in-process/mcp'), { fetch }));
  return {
    client,
    close: async () => {
      await client.close();
      await handler.close();
    },
  };
}
