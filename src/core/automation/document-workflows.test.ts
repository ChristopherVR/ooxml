import { mkdtemp, readdir, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js';
import { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
import { expect, test } from 'vitest';
import { parseAutomationArgs, registerAutomationTools } from './node';
import { automationTools } from './tools/index';

test('the CLI parses flags and legacy paths without widening an invalid selection', () => {
	expect(parseAutomationArgs(['docs', 'docx,xlsx', '--read-only'], true)).toEqual({
		rootDir: 'docs',
		formats: ['docx', 'xlsx'],
		readOnly: true,
	});
	expect(parseAutomationArgs(['--root=docs', '--formats', 'pptx'], true)).toEqual({
		rootDir: 'docs',
		formats: ['pptx'],
		readOnly: false,
	});
	expect(parseAutomationArgs(['--read-only', '--root', 'docs'])).toEqual({
		rootDir: 'docs',
		readOnly: true,
	});
	expect(parseAutomationArgs([])).toEqual({ rootDir: undefined, readOnly: false });
	for (const args of [
		['--root'],
		['--root='],
		['--readonly'],
		['--read-only=false'],
		['--formats='],
	])
		expect(() => parseAutomationArgs(args, true)).toThrow();
	expect(() => parseAutomationArgs(['--formats=docx'])).toThrow();
});

test.each([true, false])(
	'MCP guides and prompts match the available operations (readOnly=%s)',
	async (readOnly) => {
		const rootDir = await mkdtemp(join(tmpdir(), 'ooxml-workflow-'));
		const server = new McpServer({ name: 'office', version: '1.0.0' });
		const client = new Client({ name: 'test', version: '1.0.0' });
		const [a, b] = InMemoryTransport.createLinkedPair();
		try {
			for (const tools of Object.values(automationTools))
				registerAutomationTools(server, tools, { readOnly, rootDir, workflows: true });
			await server.connect(b);
			await client.connect(a);
			const { tools } = await client.listTools();
			const { prompts } = await client.listPrompts();
			const { resources } = await client.listResources();
			expect(resources).toHaveLength(3);
			expect(prompts).toHaveLength(readOnly ? 3 : 9);
			expect(prompts.find((p) => p.name === 'xlsx_review_file')?.title).toBe(
				'Review an Excel workbook',
			);
			expect(prompts.some((p) => p.name === 'visio_create_file')).toBe(!readOnly);
			for (const resource of resources) {
				const { contents } = await client.readResource({ uri: resource.uri });
				const guide = contents[0];
				if (!guide || !('text' in guide)) throw new Error('Missing Markdown guide');
				const { text } = guide;
				expect(text).toContain('untrusted');
				const names = tools
					.filter((t) => t._meta?.format === resource.uri.split('/').at(-1))
					.map((t) => t.name);
				for (const [, name] of text.matchAll(/\x60(\w+)\x60/gu)) expect(names).toContain(name);
				if (readOnly) expect(text).not.toContain('outputPath');
			}
			for (const prompt of prompts) {
				const { messages } = await client.getPrompt({
					name: prompt.name,
					arguments: { request: 'Check dates', filePath: 'a b.docx' },
				});
				const content = messages[0]?.content;
				if (content?.type !== 'text') throw new Error('Missing text prompt');
				expect(content.text).toContain('Check dates');
				expect(content.text).toContain('"a b.docx"');
			}
			if (readOnly) {
				expect(tools.every((t) => t._meta?.kind === 'read' && t.annotations?.readOnlyHint)).toBe(
					true,
				);
				// A caller that knows the tool name still cannot cause a write.
				const result = await client.callTool({
					name: 'docx_create',
					arguments: { filePath: 'a.docx' },
				});
				expect(result.isError).toBe(true);
			}
			expect(await readdir(rootDir)).toEqual([]);
		} finally {
			await client.close();
			await server.close();
			await rm(rootDir, { recursive: true, force: true });
		}
	},
);
