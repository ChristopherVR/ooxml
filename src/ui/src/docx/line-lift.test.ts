// @vitest-environment jsdom
import type { DocumentModel, Paragraph } from 'ooxml-core/docx';
import { eighthPoints, signedTwips, twips } from 'ooxml-core/docx';
import type { DecorationSet } from 'prosemirror-view';
import { EditorState } from 'prosemirror-state';
import { describe, expect, it } from 'vitest';
import { lineLiftCss } from './line-lift';
import { modelToDoc } from './model-adapter';
import { paragraphStylesPlugin } from './paragraph-styles';
import { schema } from './schema';

const paragraph = (id: string, extra: Partial<Paragraph> = {}): Paragraph => ({
	type: 'paragraph',
	id,
	runs: [{ text: `Text ${id}` }],
	...extra,
});
const spaced = (line: number, extra: Partial<Paragraph> = {}): Partial<Paragraph> => ({
	lineSpacingTwips: signedTwips(line),
	...extra,
});

function editor(...blocks: Paragraph[]) {
	const model: DocumentModel = {
		blocks,
		warnings: [],
		page: {
			width: 816,
			height: 1056,
			marginTop: 96,
			marginRight: 96,
			marginBottom: 96,
			marginLeft: 96,
		},
	};
	const plugin = paragraphStylesPlugin(() => model);
	let state = EditorState.create({ doc: modelToDoc(model), plugins: [plugin] });
	/** The lift and stacking of every paragraph, from its decoration. */
	const placed = () =>
		(plugin.props.decorations!.call(plugin, state) as DecorationSet)
			.find()
			.sort((a, b) => a.from - b.from)
			.map((decoration) => {
				const { style } = (decoration as unknown as { type: { attrs: { style: string } } }).type
					.attrs;
				return [
					/inset-block-start:(-[\d.]+px)/.exec(style)?.[1] ?? '',
					style.includes('z-index:1') ? 'above' : '',
				].join(' ');
			});
	return {
		placed,
		get state() {
			return state;
		},
		apply(change: (state: EditorState) => EditorState['tr']) {
			state = state.apply(change(state));
		},
	};
}

describe('the extra space of multiple line spacing', () => {
	it('goes below the line: the paragraph is drawn higher by the half above it', () => {
		// 11 pt is 14.667 px; double spacing adds 1.2 times that to each line.
		expect(editor(paragraph('a', spaced(480))).placed()).toEqual(['-8.8px ']);
		expect(editor(paragraph('a', spaced(360))).placed()).toEqual(['-4.4px ']);
	});

	it('leaves single, narrower, exact and at-least spacing as they are', () => {
		const { placed } = editor(
			paragraph('single', spaced(240)),
			paragraph('tight', spaced(200)),
			paragraph('exact', spaced(480, { lineSpacingRule: 'exact' })),
			paragraph('least', spaced(480, { lineSpacingRule: 'atLeast' })),
			paragraph('none'),
		);
		expect(placed()).toEqual([' ', ' ', ' ', ' ', ' ']);
	});

	it('follows the text size, by the smallest text and never less than the surface size', () => {
		const { placed } = editor(
			paragraph('big', spaced(480, { runs: [{ text: 'Big', fontSize: 24 }] })),
			paragraph(
				'mixed',
				spaced(480, {
					runs: [
						{ text: 'Big', fontSize: 24 },
						{ text: 'mid', fontSize: 15 },
					],
				}),
			),
			paragraph('small', spaced(480, { runs: [{ text: 'small', fontSize: 6 }] })),
			paragraph('empty', spaced(480, { runs: [] })),
		);
		expect(placed()).toEqual(['-19.2px ', '-12px ', '-8.8px ', '-8.8px ']);
	});

	it('leaves a paragraph whose border or shading would move with it', () => {
		const { placed } = editor(
			paragraph('shaded', spaced(480, { shadingFill: '#DDEEFF' })),
			paragraph('themed', spaced(480, { shadingThemeFill: { token: 'accent1' } })),
			paragraph(
				'boxed',
				spaced(480, { borders: { top: { style: 'single', sizeEighthPoints: eighthPoints(4) } } }),
			),
		);
		expect(placed()).toEqual([' ', ' ', ' ']);
	});

	it('stacks a paragraph above one that reaches over its last line', () => {
		const { placed } = editor(
			paragraph('single', { spacingAfterTwips: twips(0) }),
			paragraph('double', spaced(480)),
			paragraph('again', spaced(480)),
			paragraph('last'),
		);
		expect(placed()).toEqual([' above', '-8.8px ', '-8.8px ', ' ']);
	});

	it('leaves a paragraph with a drawing, and the one after it, where they are', () => {
		const drawing = editor(paragraph('a', spaced(480)), paragraph('b', spaced(480)));
		expect(drawing.placed()).toEqual(['-8.8px ', '-8.8px ']);
		drawing.apply((state) => state.tr.insert(2, schema.nodes.image!.create()));
		expect(drawing.placed()).toEqual([' ', ' ']);
	});

	it('is worked out again when typed text or a mark changes the size', () => {
		const view = editor(paragraph('a', spaced(480)), paragraph('b', spaced(480)));
		view.placed();
		view.apply((state) => state.tr.insertText('more ', 1));
		expect(view.placed()).toEqual(['-8.8px ', '-8.8px ']);
		const size = schema.marks.font!.create({ size: 24 });
		view.apply((state) => state.tr.addMark(1, state.doc.firstChild!.nodeSize - 1, size));
		expect(view.placed()[0]).toBe('-19.2px ');
	});

	it('declares nothing for a paragraph without a lift or a higher neighbour', () => {
		expect(lineLiftCss(0)).toBe('');
		expect(lineLiftCss(4, -1)).toBe('');
		expect(lineLiftCss(-1, 0, 8)).toBe('');
		expect(lineLiftCss(4, 0, 8)).toBe('inset-block-start:-4px;z-index:1;');
	});
});
