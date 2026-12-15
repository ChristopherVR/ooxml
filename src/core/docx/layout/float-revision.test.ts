import { describe, expect, it } from 'vitest';
import { createDocument, type Revision, type TextRun } from '../index';
import { layoutDocumentModel } from './layout';

const measurer = { widthOf: (text: string) => text.length * 10, lineHeightOf: () => 20 };

const picture = (revision?: Revision): TextRun => ({
	text: '',
	image: {
		relId: 'rId9',
		partName: 'word/media/image1.png',
		contentType: 'image/png',
		widthPx: 80,
		heightPx: 40,
		anchored: true,
		placement: {
			relativeFrom: 'page',
			offsetXPx: 300,
			relativeFromV: 'page',
			offsetYPx: 200,
			wrap: 'none',
		},
	},
	...(revision ? { revision } : {}),
});

function floats(run: TextRun, reviewDisplayMode: 'all' | 'final' | 'original' = 'all') {
	const model = createDocument();
	model.blocks = [{ type: 'paragraph', id: 'p', runs: [{ text: 'Lead ' }, run, { text: 'tail' }] }];
	return layoutDocumentModel(model, measurer, { reviewDisplayMode }).pages[0]?.floats ?? [];
}

describe('floating drawings inside tracked changes (#1107)', () => {
	it("carries a deleted drawing's revision and anchor offset in All Markup", () => {
		const [box] = floats(picture({ id: '1', kind: 'delete', author: 'Ada' }));
		expect(box?.revision).toEqual({
			style: expect.objectContaining({ revision: 'delete', strike: true }),
			anchorOffset: 5,
		});
	});

	it("carries an inserted or moved drawing's kind", () => {
		expect(floats(picture({ id: '1', kind: 'insert', author: 'Ada' }))[0]?.revision?.style).toEqual(
			expect.objectContaining({ revision: 'insert', underline: true }),
		);
		expect(floats(picture({ id: '1', kind: 'moveTo', author: 'Ada' }))[0]?.revision?.style).toEqual(
			{
				color: '#2e7d32',
				underline: true,
				revision: 'moveTo',
				id: '1',
			},
		);
	});

	it('drops a deleted drawing in No Markup and leaves it unmarked in Original', () => {
		const deleted = picture({ id: '1', kind: 'delete', author: 'Ada' });
		expect(floats(deleted, 'final')).toEqual([]);
		const [original] = floats(deleted, 'original');
		expect(original).toBeDefined();
		expect(original?.revision).toBeUndefined();
	});

	it('leaves an unchanged drawing unmarked', () => {
		expect(floats(picture())[0]?.revision).toBeUndefined();
	});
});
