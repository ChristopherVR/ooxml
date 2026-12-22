// @vitest-environment jsdom
// Whatever is edited, a saved and reopened document lets people edit no more than the editor showed
// as editable: random edits around editable ranges, through the whole editor.
import JSZip from 'jszip';
import { afterEach, describe, expect, it } from 'vitest';
import { editRestrictionKey, setEditableRegion } from 'ooxml-core/docx/ui';
import { joinBackward, splitBlock } from 'prosemirror-commands';
import { undo } from 'prosemirror-history';
import { TextSelection, type Transaction } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import type { DocxEditorElement } from './index';
import './index';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const W15 = 'http://schemas.microsoft.com/office/word/2012/wordml';
const START = '<w:permStart w:id="1" w:edGrp="everyone"/>';
const END = '<w:permEnd w:id="1"/>';
const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const p = (inner: string) => `<w:p>${inner}</w:p>`;
const text = (name: string) => p(run(name));

let nextId = 100;
const sdt = (properties: string, content: string) =>
	`<w:sdt><w:sdtPr><w:id w:val="${nextId++}"/>${properties}</w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
const item = (content: string) => sdt('<w15:repeatingSectionItem/>', content);
const cell = (content: string) => `<w:tc><w:tcPr/>${content}</w:tc>`;
const row = (name: string) => `<w:tr>${cell(text(`${name}0`))}${cell(text(`${name}1`))}</w:tr>`;
const table = (rows: string) =>
	`<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${rows}</w:tbl>`;

const BODIES: Record<string, string> = {
	'in items, the end inside one': sdt(
		'<w15:repeatingSection/>',
		item(text('one')) + START + item(p(run('two') + END)) + item(text('three')),
	),
	'between paragraphs': text('zero') + START + text('one') + text('two') + END + text('three'),
	'from inside a paragraph to inside another':
		p(run('ze') + START + run('ro')) + text('one') + p(run('tw') + END + run('o')) + text('three'),
	'over rows': table(row('a') + START + row('b') + END + row('c')) + text('one'),
	'over a column':
		table(
			`<w:permStart w:id="1" w:edGrp="everyone" w:colFirst="1" w:colLast="1"/>${row('a')}${row('b')}${END}${row('c')}`,
		) + text('one'),
	'in one paragraph':
		text('zero') + p(run('LO') + START + run('open') + END + run('CK')) + text('two'),
};

async function file(body: string) {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}" xmlns:w15="${W15}"><w:body>${body}${text('after')}${text('last')}<w:sectPr/></w:body></w:document>`,
	);
	return zip.generateAsync({ type: 'uint8array' });
}

const editors: DocxEditorElement[] = [];
afterEach(() => {
	for (const editor of editors.splice(0)) editor.remove();
});
async function open(bytes: Uint8Array) {
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	document.body.append(editor);
	editors.push(editor);
	await editor.load(bytes);
	return { editor, view: (editor as unknown as { view: EditorView }).view };
}

/** Each paragraph's text, with the characters people may edit in upper case and others in lower. */
function shown(view: EditorView): string[] {
	const ranges = editRestrictionKey.getState(view.state) ?? [];
	const result: string[] = [];
	view.state.doc.descendants((node, pos) => {
		if (node.type.name !== 'paragraph') return true;
		result.push(
			[...node.textContent.toLowerCase()]
				.map((letter, index) =>
					ranges.some(({ from, to }) => from <= pos + 1 + index && to >= pos + 2 + index)
						? letter.toUpperCase()
						: letter,
				)
				.join(''),
		);
		return false;
	});
	return result;
}

function random(seed: number) {
	let state = seed * 2654435761 + 1;
	return (below: number) => {
		state = (Math.imul(state ^ (state >>> 15), 2246822519) + 0x6d2b79f5) | 0;
		return ((state ^ (state >>> 13)) >>> 0) % below;
	};
}

type Node = EditorView['state']['doc'];
const paragraphs = (view: EditorView) => {
	const found: { node: Node; pos: number }[] = [];
	view.state.doc.descendants((node, pos) => {
		if (node.type.name === 'paragraph') found.push({ node, pos });
		return node.type.name !== 'paragraph';
	});
	return found;
};

/** One random edit, and what it was. */
function edit(view: EditorView, pick: (below: number) => number): string {
	const all = paragraphs(view);
	const { node, pos } = all[pick(all.length)]!;
	const at = pos + 1 + pick(node.content.size + 1);
	const dispatch = (tr: Transaction) => view.dispatch(tr);
	const caret = () =>
		dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, at)));
	const kind = pick(8);
	const name = `${['type', 'delete', 'move', 'split', 'join', 'cut', 'undo', 'exception'][kind]} ${node.textContent} ${at - pos - 1}`;
	try {
		if (kind === 0) dispatch(view.state.tr.insertText('xy', at));
		else if (kind === 1) dispatch(view.state.tr.delete(pos, pos + node.nodeSize));
		else if (kind === 2) {
			const target = all[pick(all.length)]!.pos;
			const tr = view.state.tr.delete(pos, pos + node.nodeSize);
			dispatch(tr.insert(tr.mapping.map(target), node));
		} else if (kind === 3) {
			caret();
			splitBlock(view.state, dispatch);
		} else if (kind === 4) {
			dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, pos + 1)));
			joinBackward(view.state, dispatch, view);
		} else if (kind === 5) {
			const other = all[pick(all.length)]!;
			const to = other.pos + 1 + pick(other.node.content.size + 1);
			dispatch(view.state.tr.deleteRange(Math.min(at, to), Math.max(at, to)));
		} else if (kind === 7) {
			const other = all[pick(all.length)]!;
			const to = other.pos + 1 + pick(other.node.content.size + 1);
			const on = pick(2) === 0;
			const result = setEditableRegion(view.state, on, Math.min(at, to), Math.max(at, to));
			if ('tr' in result) dispatch(result.tr);
			return `${name} to ${to} ${on ? 'on' : 'off'}`;
		} else undo(view.state, dispatch);
	} catch {
		return `${name} (refused)`;
	}
	return name;
}

const letters = (list: string[]) => list.join('\n');
/** The characters open in `saved` that were closed in the same paragraph of `before`. */
const opened = (before: string[], saved: string[]) => {
	const left = [...before];
	return saved.flatMap((text) => {
		const same = left.filter((other) => other.toLowerCase() === text.toLowerCase());
		expect(same, `${text} in ${before}`).not.toEqual([]);
		// Paragraphs of the same text: the one open most like it.
		const missing = (other: string) =>
			[...text].filter((letter, at) => letter !== other[at] && letter !== letter.toLowerCase());
		const best = same.sort((a, b) => missing(a).length - missing(b).length)[0]!;
		left.splice(left.indexOf(best), 1);
		return missing(best);
	});
};

describe('the text a saved document lets people edit', () => {
	it.each(Object.entries(BODIES))(
		'is not more than the editor showed: a range %s',
		async (_name, body) => {
			const bytes = await file(body);
			const lost: string[] = [];
			for (let seed = 1; seed <= Number(process.env.RANGE_SEEDS ?? 6); seed++) {
				const pick = random(seed);
				const { editor, view } = await open(bytes);
				const done: string[] = [];
				for (let count = 1 + pick(4); count > 0; count--) done.push(edit(view, pick));
				const before = shown(view);
				let saved: Uint8Array;
				try {
					saved = await editor.saveBytes();
				} catch (error) {
					// A save may refuse a change; it must not write one that opens more.
					done.push(String(error));
					continue;
				} finally {
					editor.remove();
				}
				const again = await open(saved);
				const after = shown(again.view);
				again.editor.remove();
				expect(
					opened(before, after),
					`seed ${seed}: ${done.join(', ')}\n${before}\n${after}`,
				).toEqual([]);
				if (letters(after) !== letters(before))
					lost.push(`${seed}: ${done.join(', ')}\n${before}\n${after}`);
			}
			if (process.env.RANGE_LOST) expect(`${lost.length}\n${lost.join('\n')}`).toBe('');
		},
		Number(process.env.RANGE_SEEDS ?? 1) * 1_000 + 60_000,
	);
});
