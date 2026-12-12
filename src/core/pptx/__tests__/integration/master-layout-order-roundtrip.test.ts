import fs from 'node:fs';
import path from 'node:path';

import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PptxHandler } from '../../core/PptxHandler';
import { requireFixture } from '../require-fixture';

const FIXTURE = requireFixture(path.resolve(__dirname, '../fixtures/theme-styles.pptx'));
const MASTER = 'ppt/slideMasters/slideMaster1.xml';
const RELS = 'ppt/slideMasters/_rels/slideMaster1.xml.rels';

function arrayBuffer(bytes: Uint8Array): ArrayBuffer {
	return bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;
}

function layoutIds(xml: string): Array<[string | undefined, string | undefined]> {
	return [...xml.matchAll(/<p:sldLayoutId id="(\d+)" r:id="(rId\d+)"\s*\/?>/gu)].map(
		([, id, relationship]) => [id, relationship],
	);
}

describe('master layout order on a dirty PPTX save', () => {
	it('keeps ordered layout ids and targets when renaming their master', async () => {
		// The native deck's relationship order differs from the master list order.
		const source = fs.readFileSync(FIXTURE);
		const before = await JSZip.loadAsync(source);
		const ids = layoutIds(await before.file(MASTER)!.async('string'));
		const relationships = await before.file(RELS)!.async('string');
		expect(ids).toHaveLength(11);
		expect(relationships.indexOf('Id="rId8"')).toBeLessThan(relationships.indexOf('Id="rId1"'));

		const handler = new PptxHandler();
		try {
			const data = await handler.load(arrayBuffer(source));
			const master = data.slideMasters?.[0];
			if (!master?.layoutPaths) throw new Error('Expected a master with layouts');
			const order = master.layoutPaths.slice();
			expect(order).toHaveLength(ids.length);
			expect(order[0]).toBe('ppt/slideLayouts/slideLayout1.xml');

			const saved = await handler.save(data.slides, {
				slideMasters: [{ ...master, name: 'Renamed master' }],
			});
			const after = await JSZip.loadAsync(saved);
			const masterXml = await after.file(MASTER)!.async('string');
			expect(masterXml).toContain('name="Renamed master"');
			expect(layoutIds(masterXml)).toStrictEqual(ids);
			expect(await after.file(RELS)!.async('string')).toBe(relationships);

			const reader = new PptxHandler();
			try {
				const reopened = await reader.load(arrayBuffer(saved));
				expect(reopened.slideMasters?.[0]).toMatchObject({
					name: 'Renamed master',
					layoutPaths: order,
				});
			} finally {
				reader.dispose();
			}
		} finally {
			handler.dispose();
		}
	});
});
