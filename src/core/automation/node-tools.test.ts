import { mkdtemp, readFile, readdir, rm, writeFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js';
import { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
import { createFileOperations, registerAutomationTools, runAutomationFileTool } from './node';
import { createDocx, inspectDocx } from './docx';
import { docxTools, findAutomationTool, xlsxTools } from './tools/index';

test('file tools read, create and edit confined files', async () => {
	const root = await mkdtemp(join(tmpdir(), 'ooxml-file-tools-'));
	const tool = (name: string) => findAutomationTool(name)!;
	try {
		const files = createFileOperations(root);
		expect(
			await runAutomationFileTool(files, tool('xlsx_create'), {
				filePath: 'book.xlsx',
				sheets: ['Data'],
			}),
		).toEqual({ filePath: 'book.xlsx', saved: true });
		await expect(
			runAutomationFileTool(files, tool('xlsx_create'), { filePath: 'book.xlsx' }),
		).rejects.toThrow();
		const saved = await runAutomationFileTool(files, tool('xlsx_set_cells'), {
			filePath: 'book.xlsx',
			outputPath: 'copy.xlsx',
			sheetIndex: 0,
			cells: [{ address: 'B2', input: '=1+1' }],
		});
		expect(saved).toMatchObject({ filePath: 'copy.xlsx', saved: true });
		expect(saved).not.toHaveProperty('bytes');
		expect(
			await runAutomationFileTool(files, tool('xlsx_read_range'), {
				filePath: 'copy.xlsx',
				sheetIndex: 0,
				range: 'B2',
			}),
		).toMatchObject({ cells: [{ address: 'B2', value: 2, formula: '1+1' }] });
		await expect(
			runAutomationFileTool(files, tool('xlsx_inspect'), { filePath: '../outside.xlsx' }),
		).rejects.toThrow('outside the configured root');
		expect((await readdir(root)).sort()).toEqual(['book.xlsx', 'copy.xlsx']);
	} finally {
		await rm(root, { recursive: true, force: true });
	}
});

test('export tools write a new file of their own format and never overwrite', async () => {
	const root = await mkdtemp(join(tmpdir(), 'ooxml-export-tools-'));
	const tool = findAutomationTool('docx_export_pdf')!;
	try {
		const files = createFileOperations(root);
		const source = await createDocx(['Item']);
		await writeFile(join(root, 'letter.docx'), source);
		const exported = await runAutomationFileTool(files, tool, {
			filePath: 'letter.docx',
			outputPath: 'letter.pdf',
		});
		expect(exported).toMatchObject({ filePath: 'letter.pdf', saved: true, report: { pages: 1 } });
		expect(exported).not.toHaveProperty('bytes');
		expect(
			new TextDecoder().decode((await readFile(join(root, 'letter.pdf'))).subarray(0, 5)),
		).toBe('%PDF-');
		expect(new Uint8Array(await readFile(join(root, 'letter.docx')))).toEqual(source);
		await expect(
			runAutomationFileTool(files, tool, { filePath: 'letter.docx', outputPath: 'letter.pdf' }),
		).rejects.toThrow();
		await expect(
			runAutomationFileTool(files, tool, { filePath: 'letter.docx', outputPath: 'copy.docx' }),
		).rejects.toThrow('Unsupported file extension');
		await expect(runAutomationFileTool(files, tool, { filePath: 'letter.docx' })).rejects.toThrow(
			'needs an outputPath',
		);
		expect((await readdir(root)).sort()).toEqual(['letter.docx', 'letter.pdf']);
	} finally {
		await rm(root, { recursive: true, force: true });
	}
});

test('MCP registration gives an export tool a required outputPath and no destructive hint', () => {
	const configs = new Map<string, Record<string, unknown>>();
	registerAutomationTools(
		{
			registerTool: (name: string, config: Record<string, unknown>) => configs.set(name, config),
		} as never,
		docxTools,
	);
	const config = configs.get('docx_export_pdf') as {
		description: string;
		inputSchema: Record<string, { isOptional(): boolean }>;
		annotations: Record<string, boolean>;
	};
	expect(Object.keys(config.inputSchema)).toEqual(['filePath', 'outputPath', 'pages']);
	expect(config.inputSchema.outputPath!.isOptional()).toBe(false);
	expect(config.annotations).toMatchObject({ readOnlyHint: false, destructiveHint: false });
	expect(config.description).toContain('never overwritten');
});

const WORD = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
const contentTypes = async (bytes: Uint8Array) =>
	(await (await JSZip.loadAsync(bytes)).file('[Content_Types].xml')!.async('string')).match(
		/wordprocessingml\.(document|template)\.main/u,
	)?.[1];

/** A Word template with one paragraph, `text`. */
async function template(text: string) {
	const zip = await JSZip.loadAsync(await createDocx([text]));
	const types = await zip.file('[Content_Types].xml')!.async('string');
	zip.file('[Content_Types].xml', types.replace(`${WORD}.document.main`, `${WORD}.template.main`));
	return zip.generateAsync({ type: 'uint8array' });
}

test('word tools read a template and write the document it makes to a new docx', async () => {
	const root = await mkdtemp(join(tmpdir(), 'ooxml-template-tools-'));
	const tool = (name: string) => findAutomationTool(name)!;
	try {
		const files = createFileOperations(root);
		const source = await template('City');
		expect(await contentTypes(source)).toBe('template');
		await writeFile(join(root, 'letter.dotx'), source);
		const read = (await runAutomationFileTool(files, tool('docx_inspect'), {
			filePath: 'letter.dotx',
		})) as Awaited<ReturnType<typeof inspectDocx>>;
		expect(read.blocks).toMatchObject([{ id: 'p0', runs: [{ text: 'City' }] }]);
		const set = { filePath: 'letter.dotx', paragraphId: 'p0', runIndex: 0, text: 'Item' };
		expect(
			await runAutomationFileTool(files, tool('docx_set_run_text'), {
				...set,
				outputPath: 'letter.docx',
			}),
		).toMatchObject({ filePath: 'letter.docx', saved: true });
		const written = new Uint8Array(await readFile(join(root, 'letter.docx')));
		expect(await contentTypes(written)).toBe('document');
		expect((await inspectDocx(written)).blocks).toMatchObject([{ runs: [{ text: 'Item' }] }]);
		expect(new Uint8Array(await readFile(join(root, 'letter.dotx')))).toEqual(source);
		await expect(runAutomationFileTool(files, tool('docx_set_run_text'), set)).rejects.toThrow(
			'never changed',
		);
		await expect(
			runAutomationFileTool(files, tool('docx_set_run_text'), {
				...set,
				outputPath: 'letter.docx',
			}),
		).rejects.toThrow();
		await expect(
			runAutomationFileTool(files, tool('docx_set_run_text'), { ...set, outputPath: 'copy.dotx' }),
		).rejects.toThrow('Unsupported file extension');
		await expect(
			runAutomationFileTool(files, tool('docx_create'), { filePath: 'new.dotx' }),
		).rejects.toThrow('Unsupported file extension');
		await writeFile(join(root, 'plain.dotx'), await createDocx(['City']));
		await expect(
			runAutomationFileTool(files, tool('docx_inspect'), { filePath: 'plain.dotx' }),
		).rejects.toThrow('not a Word template');
		await expect(
			runAutomationFileTool(files, tool('xlsx_inspect'), { filePath: 'letter.dotx' }),
		).rejects.toThrow('Unsupported file extension');
		expect((await readdir(root)).sort()).toEqual(['letter.docx', 'letter.dotx', 'plain.dotx']);
	} finally {
		await rm(root, { recursive: true, force: true });
	}
});

test('MCP registration says which word tools take a template', () => {
	const descriptions = new Map<string, string>();
	registerAutomationTools(
		{
			registerTool: (name: string, config: { description: string }) =>
				descriptions.set(name, config.description),
		} as never,
		docxTools,
	);
	expect(descriptions.get('docx_inspect')).toContain('A .dotx template is read');
	expect(descriptions.get('docx_set_run_text')).toContain('A .dotx template is read');
	expect(descriptions.get('docx_export_pdf')).toContain('A .dotx template is exported');
	expect(descriptions.get('docx_create')).not.toContain('.dotx');
});

test('the PDF export takes a template and leaves it unchanged', async () => {
	const root = await mkdtemp(join(tmpdir(), 'ooxml-template-export-'));
	const tool = findAutomationTool('docx_export_pdf')!;
	try {
		const files = createFileOperations(root);
		const source = await template('City');
		await writeFile(join(root, 'letter.dotx'), source);
		expect(
			await runAutomationFileTool(files, tool, {
				filePath: 'letter.dotx',
				outputPath: 'letter.pdf',
			}),
		).toMatchObject({ filePath: 'letter.pdf', saved: true, report: { pages: 1 } });
		expect(
			new TextDecoder().decode((await readFile(join(root, 'letter.pdf'))).subarray(0, 5)),
		).toBe('%PDF-');
		expect(new Uint8Array(await readFile(join(root, 'letter.dotx')))).toEqual(source);
		await writeFile(join(root, 'plain.dotx'), await createDocx(['City']));
		await expect(
			runAutomationFileTool(files, tool, { filePath: 'plain.dotx', outputPath: 'plain.pdf' }),
		).rejects.toThrow('not a Word template');
		expect((await readdir(root)).sort()).toEqual(['letter.dotx', 'letter.pdf', 'plain.dotx']);
	} finally {
		await rm(root, { recursive: true, force: true });
	}
});

test('MCP registration exposes the core tools with file paths and hints', async () => {
	const root = await mkdtemp(join(tmpdir(), 'ooxml-mcp-tools-'));
	const server = new McpServer({ name: 'test', version: '1.0.0' });
	registerAutomationTools(server, xlsxTools, { rootDir: root });
	const client = new Client({ name: 'test', version: '1.0.0' });
	const [a, b] = InMemoryTransport.createLinkedPair();
	try {
		await server.connect(b);
		await client.connect(a);
		const { tools } = await client.listTools();
		expect(tools.map((t) => t.name)).toEqual(xlsxTools.map((t) => t.name));
		const range = tools.find((t) => t.name === 'xlsx_read_range')!;
		expect(range.annotations).toMatchObject({ readOnlyHint: true, destructiveHint: false });
		expect(range.inputSchema.required).toEqual(['filePath', 'sheetIndex', 'range']);
		const edit = tools.find((t) => t.name === 'xlsx_set_cells')!;
		expect(Object.keys(edit.inputSchema.properties ?? {})).toContain('outputPath');
		expect(edit.annotations).toMatchObject({ readOnlyHint: false, destructiveHint: true });

		const created = await client.callTool({
			name: 'xlsx_create',
			arguments: { filePath: 'new.xlsx' },
		});
		expect(created.isError).toBeFalsy();
		const filled = await client.callTool({
			name: 'xlsx_read_filled_cells',
			arguments: { filePath: 'new.xlsx', maxCells: 5 },
		});
		const [content] = filled.content as { type: string; text: string }[];
		expect(JSON.parse(content!.text)).toMatchObject({ truncated: false });
		const missing = await client.callTool({
			name: 'xlsx_inspect',
			arguments: { filePath: 'missing.xlsx' },
		});
		expect(missing.isError).toBe(true);
	} finally {
		await client.close();
		await server.close();
		await rm(root, { recursive: true, force: true });
	}
});
