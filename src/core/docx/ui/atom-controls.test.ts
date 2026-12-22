// The inline controls of pictures and other inline objects, which are part of the object's run
// properties and not a mark: every command, lock and paste reads and keeps them as it does those of
// text.
import { history, undo } from 'prosemirror-history';
import { Fragment, Schema, Slice, type Node as ProseMirrorNode } from 'prosemirror-model';
import { EditorState, NodeSelection, TextSelection, type Transaction } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { describe, expect, it } from 'vitest';
import type { ContentControl } from '../content-control-model';
import {
	canReplaceControl,
	deleteToPlaceholder,
	typeOverPlaceholder,
	updateControlProperties,
} from './content-control-commands';
import { contentControlPlugin } from './content-control-guard';
import { insertContentControl, newControlId, placeForControl } from './content-control-insert';
import { pastedControlSlice } from './content-control-paste';
import { pastedControlSources } from './content-control-sources';
import {
	controlAtSelection,
	controlsOf,
	controlSpans,
	markOfControls,
	sharedControls,
} from './content-control-spans';
import { changesContentControlTags } from './content-control-tag-changes';
import { markSpecs } from './schema-marks';

const schema = new Schema({
	nodes: {
		doc: { content: 'paragraph+' },
		paragraph: { content: 'inline*', attrs: { contentControl: { default: null } } },
		text: { group: 'inline' },
		image: {
			group: 'inline',
			inline: true,
			attrs: { format: { default: null }, partName: { default: 'a.png' } },
		},
	},
	marks: markSpecs,
});
const control = (id: string, more: Partial<ContentControl> = {}): ContentControl => ({
	id,
	level: 'inline',
	kind: 'richText',
	...more,
});
const picture = (id: string, more: Partial<ContentControl> = {}) =>
	control(id, { kind: 'picture', ...more });
/** A picture in the controls `chain`, with a run property of its own. */
const image = (...chain: ContentControl[]) =>
	schema.node('image', {
		format: JSON.stringify({
			bold: true,
			...(chain.length && { contentControl: chain.at(-1) }),
			...(chain.length > 1 && { outerContentControls: chain.slice(0, -1) }),
		}),
	});
const text = (value: string, ...chain: ContentControl[]) => {
	const mark = markOfControls(schema, chain);
	return schema.text(value, mark ? [mark] : []);
};
function state(nodes: ProseMirrorNode[], from = 1, to = from): EditorState {
	const doc = schema.node('doc', null, [schema.node('paragraph', null, nodes)]);
	return EditorState.create({
		doc,
		plugins: [history(), contentControlPlugin()],
		selection: TextSelection.create(doc, from, to),
	});
}
const onPicture = (start: EditorState, pos: number) =>
	start.apply(start.tr.setSelection(NodeSelection.create(start.doc, pos)));
/** The content with a bracket for each control: `[2:a[1:*]]`. */
function shape(doc: ProseMirrorNode): string {
	let out = '';
	let open: readonly ContentControl[] = [];
	const go = (chain: readonly ContentControl[]) => {
		const kept = sharedControls(open, chain).length;
		out += ']'.repeat(open.length - kept);
		for (const { id } of chain.slice(kept)) out += `[${/^\d$/.test(id) ? id : 'new'}:`;
		open = chain;
	};
	doc.descendants((node) => {
		if (!node.isInline) return true;
		go(controlsOf(node));
		out += node.text ?? '*';
		return false;
	});
	go([]);
	return out;
}
const spanOf = (start: EditorState, id: string) =>
	controlSpans(start.doc).find((span) => span.control.id === id)!;
const apply = (start: EditorState, tr: Transaction | undefined) => start.apply(tr!);

describe('the controls of a picture', () => {
	it('are spans, one with the text around it that they hold too', () => {
		const start = state([text('aa', control('1')), image(control('1')), text('bb', control('1'))]);
		expect(controlSpans(start.doc)).toEqual([
			{ control: control('1'), level: 'inline', from: 1, to: 6 },
		]);
		const nested = state([text('a', control('1')), image(control('1'), picture('2'))]);
		expect(
			controlSpans(nested.doc).map(({ from, to, outer }) => [from, to, outer?.[0]?.id]),
		).toEqual([
			[1, 3, undefined],
			[2, 3, '1'],
		]);
		expect(controlAtSelection(onPicture(nested, 2))?.control.id).toBe('2');
	});

	it('that hold no control, or are not JSON, are none', () => {
		for (const format of [
			'{"contentControl":{"id":7}}',
			'"contentControl"',
			'{"contentControl"',
			null,
		])
			expect(controlSpans(state([schema.node('image', { format })]).doc)).toEqual([]);
	});

	it('count for the id of a new control', () => {
		const start = state([image(picture('5'))]);
		for (let i = 0; i < 20; i++) expect(newControlId(start.doc)).not.toBe('5');
	});

	it('stay, locked or not, when text around the picture is put in a control', () => {
		for (const lock of [undefined, 'sdtContentLocked'] as const) {
			const start = state([text('a'), image(picture('2', lock && { lock })), text('b')], 1, 4);
			const next = apply(start, insertContentControl(start, 'richText'));
			expect(shape(next.doc)).toBe('[new:a[2:*]b]');
			const node = next.doc.nodeAt(2)!;
			expect(node.marks).toEqual([]);
			expect(JSON.parse(node.attrs.format)).toMatchObject({
				bold: true,
				contentControl: { id: '2' },
			});
			let undone = next;
			undo(next, (tr) => (undone = next.apply(tr)));
			expect(shape(undone.doc)).toBe('a[2:*]b');
			// A plain text control holds no other control.
			expect(insertContentControl(start, 'text')).toBeUndefined();
		}
	});

	it('keep a locked picture from being replaced, deleted or changed', () => {
		const start = state([text('a'), image(picture('2', { lock: 'sdtLocked' })), text('b')], 1, 4);
		expect(insertContentControl(start, 'checkbox')).toBeUndefined();
		expect(shape(start.apply(start.tr.delete(1, 4)).doc)).toBe('a[2:*]b');
		expect(start.apply(start.tr.setNodeAttribute(2, 'partName', 'b.png')).doc).not.toBe(start.doc);
		const inside = state([
			text('a', control('1')),
			image(control('1'), picture('2', { lock: 'sdtLocked' })),
		]);
		expect(canReplaceControl(inside, spanOf(inside, '1'))).toBe(false);
		const content = state([image(picture('2', { lock: 'contentLocked' }))]);
		expect(content.apply(content.tr.setNodeAttribute(1, 'partName', 'b.png')).doc).toBe(
			content.doc,
		);
		expect(content.apply(content.tr.replaceWith(1, 2, image(picture('2')))).doc).toBe(content.doc);
		expect(content.apply(content.tr.delete(1, 2)).doc).not.toBe(content.doc);
	});

	it('hold an outer lock for the picture, also for a new control on it', () => {
		const start = state([
			text('a', control('1', { lock: 'contentLocked' })),
			image(control('1', { lock: 'contentLocked' })),
		]);
		expect(start.apply(start.tr.delete(2, 3)).doc).toBe(start.doc);
		expect(placeForControl(onPicture(start, 2))).toBeUndefined();
	});

	it('take new properties, which undo takes back even when they lock it', () => {
		const start = state([text('a', control('1')), image(control('1'), picture('2'))]);
		const next = apply(
			start,
			updateControlProperties(
				start,
				spanOf(start, '2'),
				picture('2', { lock: 'sdtContentLocked' }),
			),
		);
		expect(controlsOf(next.doc.nodeAt(2))).toEqual([
			control('1'),
			picture('2', { lock: 'sdtContentLocked' }),
		]);
		let undone = next;
		undo(next, (tr) => (undone = next.apply(tr)));
		expect(undone.doc.eq(start.doc)).toBe(true);
	});

	it('go with a temporary control once its text is edited', () => {
		const temporary = control('1', { temporary: true });
		const start = state([text('aa', temporary), image(temporary, picture('2'))]);
		const next = start.apply(start.tr.insertText('x', 2));
		expect(shape(next.doc)).toBe('axa[2:*]');
	});

	it('leave typing and deleting at a picture control to the editor', () => {
		const start = state([text('a'), image(picture('2', { showingPlaceholder: true }))]);
		const selected = onPicture(start, 2);
		expect(typeOverPlaceholder(start, 2, 'x')).toBeUndefined();
		expect(typeOverPlaceholder(selected, 2, 'x', 3)).toBeUndefined();
		expect(
			deleteToPlaceholder(onPicture(state([text('a'), image(picture('2'))]), 2), 'backward'),
		).toBeUndefined();
	});

	it('get new ids when pasted beside their source, and lose what another page made up', () => {
		const start = state([text('a'), image(picture('2'))]);
		const slice = new Slice(
			Fragment.from(image(picture('2', { sourceXml: '<w:sdtPr/>', alias: 7 as never }))),
			0,
			0,
		);
		const view = { state: start } as unknown as EditorView;
		const pasted = pastedControlSlice(pastedControlSources(slice, start.doc), view);
		const [held] = controlsOf(pasted.content.firstChild);
		expect(held).toMatchObject({ kind: 'picture' });
		expect(held!.id).not.toBe('2');
		expect(Object.keys(held!)).not.toEqual(expect.arrayContaining(['sourceXml']));
		expect(pasted.content.firstChild!.attrs.format).not.toMatch(/sourceXml|alias/);
		const broken = schema.node('image', { format: '{"bold":true,"contentControl":{"id":{}}}' });
		const cleaned = pastedControlSources(new Slice(Fragment.from(broken), 0, 0), start.doc);
		expect(cleaned.content.firstChild!.attrs.format).toBe('{"bold":true}');
	});

	it('draw their tags anew when they change', () => {
		const start = state([text('a'), image()]);
		const tagged = picture('2', { appearance: 'tags' });
		const { format } = image(tagged).attrs;
		expect(changesContentControlTags(start.tr.setNodeAttribute(2, 'format', format), false)).toBe(
			true,
		);
		const shown = state([text('a'), image(tagged)]);
		expect(changesContentControlTags(shown.tr.delete(2, 3), true)).toBe(true);
		expect(changesContentControlTags(shown.tr.setNodeAttribute(2, 'partName', 'b'), true)).toBe(
			false,
		);
	});
});
