import { createRequire } from 'node:module';
import { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
import { visioTools } from 'ooxml-core/automation';
import { documentServerInstructions, registerAutomationTools } from 'ooxml-core/automation/node';

/** Allows a combined server to refuse older packages that would ignore the read-only flag. */
export const supportsReadOnly = true;

export function registerTools(server, options = {}) {
	registerAutomationTools(server, visioTools, { ...options, workflows: true });
}

const { version } = createRequire(import.meta.url)('../package.json');

export function createServer(options = {}) {
	const server = new McpServer(
		{ name: 'visio-viewer-tools', version },
		{
			instructions: documentServerInstructions(['visio'], options.readOnly),
		},
	);
	registerTools(server, options);
	return server;
}
