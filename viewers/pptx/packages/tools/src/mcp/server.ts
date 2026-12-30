import { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
import { documentServerInstructions, registerAutomationTools } from 'ooxml-core/automation/node';
import { pptxTools } from 'ooxml-core/pptx/automation';

// The bundler inlines only `version`; the server reports this package's own release to clients.
import { version } from '../../package.json';

/** Optional configuration for the MCP server. */
export interface McpContextOptions {
	/**
	 * Root directory under which all `filePath` arguments are scoped.
	 * Defaults to `process.env.PPTX_TOOLS_ROOT` if set, else `process.cwd()` with a warning.
	 */
	rootDir?: string;
	readOnly?: boolean;
}

export const supportsReadOnly = true;

export function createServer(options?: McpContextOptions): McpServer {
	const server = new McpServer(
		{ name: 'pptx-viewer-tools', version },
		{
			instructions: documentServerInstructions(['pptx'], options?.readOnly),
		},
	);
	registerTools(server, options);
	return server;
}

/**
 * Registers the core's PowerPoint tools as file tools under the root. The tools (names,
 * schemas, operations) are `pptxTools` in `ooxml-core/pptx/automation`, registered the same way
 * as the Word, Excel and Visio tools.
 */
export function registerTools(server: McpServer, options?: McpContextOptions): void {
	let rootDir = options?.rootDir ?? process.env['PPTX_TOOLS_ROOT'];
	if (!rootDir) {
		process.stderr.write(
			'pptx-viewer-tools: no root configured (--root or PPTX_TOOLS_ROOT); using the current working directory\n',
		);
		rootDir = process.cwd();
	}
	registerAutomationTools(server, pptxTools, {
		rootDir,
		readOnly: options?.readOnly,
		workflows: true,
	});
}
