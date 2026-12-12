import { readFileSync } from 'node:fs';

import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PptxHandler } from '../../index';

const fixture = new URL('../fixtures/e2e/connection-sites.pptx', import.meta.url);

describe('connector endpoint editing through save and reopen', () => {
	it('detaches the moved end without changing a new binding or a different connector', async () => {
		const handler = new PptxHandler();
		const data = await handler.load(Uint8Array.from(readFileSync(fixture)).buffer);
		const slide = data.slides[0]!;
		const connector = slide.elements.find((element) => element.name === 'Tri Link');
		const other = slide.elements.find((element) => element.name === 'ChartPlus Link');
		if (connector?.type !== 'connector' || other?.type !== 'connector') {
			throw new Error('Expected both fixture connectors');
		}
		expect(connector.shapeStyle?.connectorStartConnection).toStrictEqual({
			shapeId: '2',
			connectionSiteIndex: 0,
		});
		expect(other.shapeStyle?.connectorStartConnection?.shapeId).toBe('4');
		connector.shapeStyle = {
			...connector.shapeStyle,
			connectorStartConnection: null,
			connectorEndConnection: { shapeId: '4', connectionSiteIndex: 1 },
		};
		slide.isDirty = true;

		const saved = await handler.save(data.slides);
		const xml = await (await JSZip.loadAsync(saved)).file('ppt/slides/slide1.xml')!.async('string');
		expect(xml).not.toMatch(/<a:stCxn id="2"/);
		const reopened = await new PptxHandler().load(Uint8Array.from(saved).buffer);
		const reopenedShape = reopened.slides[0]!.elements.find((item) => item.name === 'Tri Link');
		const reopenedOther = reopened.slides[0]!.elements.find(
			(item) => item.name === 'ChartPlus Link',
		);
		expect(reopenedShape).toMatchObject({
			shapeStyle: { connectorEndConnection: { shapeId: '4', connectionSiteIndex: 1 } },
		});
		expect(reopenedShape).not.toHaveProperty('shapeStyle.connectorStartConnection');
		expect(reopenedOther).toMatchObject({
			shapeStyle: { connectorStartConnection: { shapeId: '4', connectionSiteIndex: 1 } },
		});
	});
});
