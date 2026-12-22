import { Schema } from 'prosemirror-model';
import { displayedPageColor } from '../../../docx/page-background';
import { fieldMarkerNodeSpec } from '../../../docx/ui/break-note-schema';
import { imageNodeSpec } from '../../../docx/ui/inline-content-schema';
import { tableCellStyle } from '../../../docx/ui/table-render';
import type { SecurityCase } from '../case';

const schema = new Schema({
	nodes: {
		doc: { content: 'inline*' },
		text: { group: 'inline' },
		fieldMarker: fieldMarkerNodeSpec,
		image: imageNodeSpec,
	},
});
const child = (name: 'fieldMarker' | 'image', attrs: Record<string, unknown>) => {
	const spec = schema.nodes[name].spec.toDOM!(schema.nodes[name].create(attrs));
	return typeof (spec as unknown as readonly unknown[])[2];
};

// A room lets a co-author put any value into the attributes that the editor draws.
export const cases: readonly SecurityCase[] = [
	{
		name: 'attributes from a room are drawn as text and as checked colours only',
		limits: { ms: 1_000, heapMb: 64 },
		run() {
			const markup = ['p', { title: 'x' }];
			const formField = { kind: 'dropDown', dropDown: { entries: [markup] } };
			const color = '#000000;margin:9px';
			const style = tableCellStyle({
				shadingFill: color,
				borders: JSON.stringify({ top: { style: 'single', color } }),
			});
			return [
				child('fieldMarker', { format: JSON.stringify({ formField }) }),
				child('image', { unsupported: markup }),
				style.includes('margin'),
				displayedPageColor({ pageColor: '000000 none' }) ?? null,
			];
		},
		expected: ['string', 'string', false, null],
	},
];
