import type { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
export type OfficeFormat = 'docx' | 'xlsx' | 'visio' | 'pptx';
export interface ServerOptions {
	rootDir?: string;
	/** Register only read tools. Requires a compatible version of every selected format. */
	readOnly?: boolean;
	formats?: OfficeFormat[];
	registrations?: Partial<
		Record<
			OfficeFormat,
			{
				supportsReadOnly?: boolean;
				registerTools(server: McpServer, options: { rootDir?: string; readOnly?: boolean }): void;
			}
		>
	>;
}
export function createServer(options?: ServerOptions): Promise<McpServer>;
