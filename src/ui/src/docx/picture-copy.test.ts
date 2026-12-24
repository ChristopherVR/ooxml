// @vitest-environment jsdom
import { createDocument, type PendingMediaPart } from 'ooxml-core/docx';
import { EditorState, NodeSelection } from 'prosemirror-state';
import { EditorView } from 'prosemirror-view';
import { afterEach, expect, it } from 'vitest';
import { pictureCopyPlugin } from './picture-copy';
import { schema } from './schema';

afterEach(() => (document.body.innerHTML = ''));

it('gives a picture copied from imported content a part of its own', () => {
	const bytes = new Uint8Array([1, 2, 3]);
	const shown = 'altChunk1-word/media/image1.png';
	const pendingMedia = new Map<string, PendingMediaPart>();
	const plugin = pictureCopyPlugin({
		media: (partName) => (partName === shown ? bytes : undefined),
		newMediaPartName: () => 'word/media/new.png',
		stageMedia: () => {},
		pendingMedia,
		source: () => bytes,
		model: () => createDocument(),
		locale: () => 'en',
		reportError: (error) => {
			throw error;
		},
	});
	const image = schema.nodes.image!.create({ partName: shown, contentType: 'image/png' });
	const doc = schema.node('doc', null, [schema.node('paragraph', null, [image])]);
	const view = new EditorView(document.body.appendChild(document.createElement('div')), {
		state: EditorState.create({ doc, plugins: [plugin] }),
	});
	view.dispatch(view.state.tr.setSelection(NodeSelection.create(view.state.doc, 1)));
	const { dom } = view.serializeForClipboard(view.state.selection.content());
	// jsdom has no ClipboardEvent, which a paste without an event makes.
	view.pasteHTML(dom.innerHTML, new Event('paste') as ClipboardEvent);
	const parts: string[] = [];
	view.state.doc.descendants((node) => {
		if (node.type.name === 'image') parts.push(node.attrs.partName);
	});
	expect(parts).toEqual(['word/media/new.png']);
	expect(pendingMedia.get('word/media/new.png')?.bytes).toEqual(bytes);
	view.destroy();
});

it('takes no paste of a drawing in a document that cannot be edited', () => {
	const doc = schema.node('doc', null, [schema.node('paragraph')]);
	const plugin = pictureCopyPlugin({
		media: () => undefined,
		newMediaPartName: () => 'word/media/new.png',
		stageMedia: () => {},
		pendingMedia: new Map(),
		source: () => new Uint8Array(),
		model: () => createDocument(),
		locale: () => 'en',
		reportError: () => {},
	});
	const view = new EditorView(document.body.appendChild(document.createElement('div')), {
		state: EditorState.create({ doc, plugins: [plugin] }),
		editable: () => false,
	});
	const event = Object.assign(new Event('paste', { bubbles: true, cancelable: true }), {
		clipboardData: { getData: () => '<img data-rel-id="drawing#1">' },
	});
	view.dom.dispatchEvent(event);
	expect(event.defaultPrevented).toBe(false);
	view.destroy();
});
