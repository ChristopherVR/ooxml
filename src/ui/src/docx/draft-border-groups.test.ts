// @vitest-environment jsdom
import { describe, expect, it } from 'vitest';
import { EditorState } from 'prosemirror-state';
import { EditorView } from 'prosemirror-view';
import { eighthPoints, twips, type DocumentModel, type Paragraph } from 'ooxml-core/docx';

type ParagraphBorders = NonNullable<Paragraph['borders']>;
type Side = NonNullable<ParagraphBorders['top']>;
import { modelToDoc } from './model-adapter';
import { paragraphStylesPlugin } from './paragraph-styles';

const side: Side = {
	style: 'single',
	sizeEighthPoints: eighthPoints(12),
	spacePoints: 1,
	color: '#000000',
};
const box: ParagraphBorders = {
	top: side,
	left: { ...side, spacePoints: 4 },
	bottom: side,
	right: { ...side, spacePoints: 4 },
};

const paragraph = (id: string, text: string, extra: Partial<Paragraph> = {}): Paragraph => ({
	type: 'paragraph',
	id,
	runs: text ? [{ text }] : [],
	...extra,
});

function draft(blocks: Paragraph[]) {
	const model: DocumentModel = {
		blocks,
		page: {
			width: 816,
			height: 1056,
			marginTop: 96,
			marginRight: 96,
			marginBottom: 96,
			marginLeft: 96,
		},
		warnings: [],
	};
	const view = new EditorView(document.createElement('div'), {
		state: EditorState.create({
			doc: modelToDoc(model),
			plugins: [paragraphStylesPlugin(() => model)],
		}),
	});
	const styles = Array.from(view.dom.querySelectorAll('p'), (p) => p.style);
	return { view, styles };
}

describe('Draft view paragraph border groups (#703)', () => {
	it('draws consecutive paragraphs with the same borders as one box', () => {
		const shaded = { borders: box, shadingFill: '#D9D9D9' };
		const { view, styles } = draft([
			paragraph('a', 'Before'),
			paragraph('b', '', shaded),
			paragraph('c', 'Boxed', { ...shaded, spacingAfterTwips: twips(150) }),
			paragraph('d', '', shaded),
			paragraph('e', 'After'),
		]);
		try {
			const [, first, middle, last] = styles as [
				CSSStyleDeclaration,
				CSSStyleDeclaration,
				CSSStyleDeclaration,
				CSSStyleDeclaration,
			];
			expect(first.borderTopStyle).toBe('solid');
			expect(first.borderBottomStyle).toBe('none');
			expect(middle.borderTopStyle).toBe('none');
			expect(middle.borderBottomStyle).toBe('none');
			expect(middle.borderLeftStyle).toBe('solid');
			expect(middle.borderRightStyle).toBe('solid');
			expect(last.borderTopStyle).toBe('none');
			expect(last.borderBottomStyle).toBe('solid');
			// The spacing between grouped paragraphs is inside the box, so the sides and shading
			// run through it.
			expect(middle.marginBottom).toBe('0px');
			expect(middle.paddingBottom).toBe('10px');
			for (const style of [first, middle, last])
				expect(style.backgroundColor).toBe('rgb(217, 217, 217)');
		} finally {
			view.destroy();
		}
	});

	it('keeps paragraphs with different borders as separate boxes', () => {
		const { view, styles } = draft([
			paragraph('a', 'One', { borders: box }),
			paragraph('b', 'Two', { borders: { ...box, left: { ...side, spacePoints: 8 } } }),
		]);
		try {
			for (const style of styles) {
				expect(style.borderTopStyle).toBe('solid');
				expect(style.borderBottomStyle).toBe('solid');
			}
		} finally {
			view.destroy();
		}
	});

	it('draws the between line inside the group', () => {
		const borders = { ...box, between: { ...side, sizeEighthPoints: eighthPoints(4) } };
		const { view, styles } = draft([
			paragraph('a', 'One', { borders }),
			paragraph('b', 'Two', { borders }),
		]);
		try {
			expect(styles[0]?.borderBottomStyle).toBe('none');
			expect(styles[1]?.borderTopStyle).toBe('solid');
			expect(styles[1]?.borderTopWidth).toBe('1px');
		} finally {
			view.destroy();
		}
	});
});
