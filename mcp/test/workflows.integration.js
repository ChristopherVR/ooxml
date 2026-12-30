// Run after building ooxml-core and pptx-viewer-mcp. Exercise the exact examples shipped to agents.
import assert from 'node:assert/strict';
import { mkdtemp, readFile, readdir, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test } from 'node:test';
import { fileURLToPath } from 'node:url';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { StdioClientTransport } from '@modelcontextprotocol/sdk/client/stdio.js';

const cli = fileURLToPath(new URL('../src/cli.js', import.meta.url));
const references = new URL('../skills/ooxml-documents/references/', import.meta.url);

async function connect(root, ...flags) {
	const client = new Client({ name: 'ooxml-example', version: '1.0.0' });
	await client.connect(
		new StdioClientTransport({
			command: process.execPath,
			args: [cli, '--root', root, ...flags],
		}),
	);
	return client;
}

test('the skill converts spreadsheet evidence into editable slides and a report', async () => {
	const root = await mkdtemp(join(tmpdir(), 'office-example-'));
	const client = await connect(root);
	try {
		const { tools } = await client.listTools();
		assert.equal((await client.listPrompts()).prompts.length, 12);
		const { resources } = await client.listResources();
		assert.equal(resources.length, 4);
		const names = new Set(tools.map((t) => t.name));
		const checkNames = (text) => {
			for (const [, name] of text.matchAll(/\x60([a-z]+_[a-z_]+)\x60/gu))
				assert.ok(names.has(name), `Unknown tool ${name}`);
		};
		for (const { uri } of resources) {
			const { contents } = await client.readResource({ uri });
			checkNames(contents[0].text);
		}
		const results = new Map();
		for (const ref of ['excel', 'powerpoint', 'word', 'visio']) {
			const source = await readFile(new URL(`${ref}.md`, references), 'utf8');
			checkNames(source);
			for (const [, example] of source.matchAll(/\x60{3}json\r?\n([\s\S]*?)\x60{3}/gu)) {
				const call = JSON.parse(example);
				const result = await client.callTool(call);
				assert.ok(!result.isError, result.content[0].text);
				results.set(call.name, JSON.parse(result.content[0].text));
			}
		}
		const cells = results.get('xlsx_read_range').cells;
		const value = (address) => cells.find((cell) => cell.address === address).value;
		assert.equal(value('B4'), 17);
		const { chartData } = results.get('get_slide').elements.find((e) => e.type === 'chart');
		assert.deepEqual(chartData.categories, [value('A2'), value('A3')]);
		assert.deepEqual(chartData.series[0].values, [value('B2'), value('B3')]);
		const page = results.get('visio_inspect').pages[0];
		assert.deepEqual(
			page.connectors.map((c) => c.toShapeId),
			['1', '2', '2', '3'],
		);
		assert.deepEqual(await readdir(root).then((entries) => entries.sort()), [
			'orders.vsdx',
			'orders.xlsx',
			'pilot.docx',
			'pilot.pptx',
		]);

		const reader = await connect(root, '--formats=docx,pptx', '--read-only');
		try {
			const { tools } = await reader.listTools();
			assert.ok(tools.every((tool) => tool.annotations.readOnlyHint));
			assert.match(reader.getInstructions(), /Only read tools/);
			assert.doesNotMatch(reader.getInstructions(), /xlsx/);
			assert.deepEqual((await reader.listPrompts()).prompts.map((p) => p.name).sort(), [
				'docx_review_file',
				'pptx_review_file',
			]);
			const doc = await reader.callTool({
				name: 'docx_inspect',
				arguments: { filePath: 'pilot.docx' },
			});
			assert.match(doc.content[0].text, /17 more orders/);
			const denied = await reader.callTool({
				name: 'docx_create',
				arguments: { filePath: 'denied.docx' },
			});
			assert.equal(denied.isError, true);
			assert.ok(!(await readdir(root)).includes('denied.docx'));
		} finally {
			await reader.close();
		}
	} finally {
		await client.close();
		await rm(root, { recursive: true, force: true });
	}
});
