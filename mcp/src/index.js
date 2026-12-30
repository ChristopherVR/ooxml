import { createRequire } from 'node:module';
import { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';

const modules = {
	docx: 'docx-viewer-mcp',
	xlsx: 'xlsx-viewer-mcp',
	visio: 'visio-viewer-mcp',
	pptx: 'pptx-viewer-mcp/mcp',
};

/** The server reports this package's own version to MCP clients. */
const { version } = createRequire(import.meta.url)('../package.json');

export async function createServer(options = {}) {
	const formats = options.formats ?? Object.keys(modules);
	if (!formats.length || new Set(formats).size !== formats.length)
		throw new Error('Select at least one format, with no duplicates');
	const registrations = await Promise.all(
		formats.map(async (format) => {
			if (!Object.hasOwn(modules, format)) throw new Error(`Unknown format: ${format}`);
			const implementation =
				options.registrations?.[format] ??
				(await import(modules[format]).catch((error) => {
					throw new Error(
						`Install a compatible ${format}-viewer-mcp package before enabling ${format}`,
						{ cause: error },
					);
				}));
			if (typeof implementation.registerTools !== 'function')
				throw new Error(`${format}-viewer-mcp must export registerTools; update that package`);
			if (options.readOnly && implementation.supportsReadOnly !== true)
				throw new Error(`Update ${format}-viewer-mcp before using read-only mode`);
			return implementation.registerTools;
		}),
	);
	// Supplied registrations may have a different vocabulary. Only recommend entry
	// points for the built-in catalogues actually loaded into this server.
	const standard = formats.filter((format) => !options.registrations?.[format]);
	const config = {};
	if (standard.length) {
		const { documentServerInstructions } = await import('ooxml-core/automation/node');
		config.instructions = documentServerInstructions(standard, options.readOnly);
	}
	const server = new McpServer({ name: 'ooxml-tools', version }, config);
	for (const register of registrations)
		register(server, { rootDir: options.rootDir, readOnly: options.readOnly ?? false });
	return server;
}
