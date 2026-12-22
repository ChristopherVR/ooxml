// @vitest-environment jsdom
// Repeating section items and the new section and picture controls through the whole editor, with
// its real plugin set: one undo step, locks, tracked changes, protection, headers, two co-authors.
import JSZip from 'jszip';
import { afterEach, describe, expect, it, vi } from 'vitest';
import {
	CONTROL_EDIT_META,
	controlsOf,
	controlSpans,
	updateControlProperties,
} from 'ooxml-core/docx/ui';
import { undo, redo } from 'prosemirror-history';
import { NodeSelection, TextSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import {
	createCollabSession,
	createMemoryHub,
	transportProvider,
	type CollabSession,
} from 'ooxml-core/collab';
import type { DocxEditorElement } from './index';
import './index';
import { insertPartsAction } from './insert-parts-open';
import { matchSelection } from './match-selection';
import { readBytes } from './picture-commands';
import { acceptAllChanges } from './review-commands';
import { selectedPictureControl } from './repeating-item-state';
import { encodePng } from 'ooxml-core/drawingml';
import { computeMenuItems, menuStateFromView } from './context-menu-items';
import { strings } from './localization-strings';
import { repeatingItemAt } from './repeating-item-state';
import { repeatingItemButtonPlugin } from './repeating-item-button';
import { EditorState } from 'prosemirror-state';
import { EditorView as View } from 'prosemirror-view';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const W15 = 'http://schemas.microsoft.com/office/word/2012/wordml';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const p = (text: string) => `<w:p>${run(text)}</w:p>`;
let nextId = 100;
const sdt = (properties: string, content: string) =>
	`<w:sdt><w:sdtPr><w:id w:val="${nextId++}"/>${properties}</w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
const item = (content: string) => sdt('<w15:repeatingSectionItem/>', content);
const section = (items: string, inside = '') =>
	sdt(`<w15:repeatingSection>${inside}</w15:repeatingSection>`, items);
const cell = (content: string, pr = '') =>
	`<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${pr}</w:tcPr>${content}</w:tc>`;
const table = (rows: string) =>
	`<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${rows}</w:tbl>`;
const row = (text: string) => `<w:tr>${cell(p(text))}${cell(p(`${text} b`))}</w:tr>`;

async function file(body: string, extra: Record<string, string> = {}, sectPr = '') {
	const zip = new JSZip();
	zip.file(
		'[Content_Types].xml',
		'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
	);
	zip.file(
		'_rels/.rels',
		`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`,
	);
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}" xmlns:w15="${W15}" xmlns:r="${R}"><w:body>${body}${p('After')}${sectPr}</w:body></w:document>`,
	);
	for (const [name, xml] of Object.entries(extra)) zip.file(name, xml);
	return zip.generateAsync({ type: 'uint8array' });
}

const editors: DocxEditorElement[] = [];
const sessions: CollabSession[] = [];
const internals = (editor: DocxEditorElement) =>
	editor as unknown as { view: EditorView; core: import('./editor-core').EditorCore };
const viewOf = (editor: DocxEditorElement) => internals(editor).view;
afterEach(() => {
	for (const editor of editors.splice(0)) {
		editor.stopCollaboration(true);
		editor.remove();
	}
	for (const session of sessions.splice(0)) session.destroy();
	vi.restoreAllMocks();
});

async function open(bytes: Uint8Array) {
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	document.body.append(editor);
	editors.push(editor);
	await editor.load(bytes);
	return editor;
}
function caretIn(view: EditorView, text: string) {
	let at = -1;
	view.state.doc.descendants((node, pos) => {
		if (at < 0 && node.isTextblock && node.textContent.includes(text)) at = pos + 1;
		return at < 0;
	});
	expect(at, text).toBeGreaterThan(0);
	view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, at)));
}
const texts = (view: EditorView) => {
	const found: string[] = [];
	view.state.doc.descendants((node) => {
		if (node.isTextblock) found.push(node.textContent);
		return !node.isTextblock;
	});
	return found;
};
const notice = (editor: DocxEditorElement) =>
	editor.shadowRoot!.querySelector('.dve-protection-notice')?.textContent;
const coreOf = (editor: DocxEditorElement) => internals(editor).core;
/** Runs a command of the context menu by its id, as a click on it does. */
async function choose(editor: DocxEditorElement, id: string, view = viewOf(editor)) {
	const found = computeMenuItems(menuStateFromView(view, false)).find((entry) => entry.id === id)!;
	expect(found.disabled, id).toBe(false);
	if (found.command.kind !== 'ribbon') throw new Error(id);
	const before = view.state.doc;
	coreOf(editor).inserts.handle(found.command.action);
	await vi.waitFor(() => {
		if (view.state.doc === before && !notice(editor)) throw new Error('waiting');
	});
}
async function xmlOf(editor: DocxEditorElement, part = 'word/document.xml') {
	const zip = await JSZip.loadAsync(await readBytes(await editor.save()));
	return { zip, xml: await zip.file(part)!.async('string') };
}
const unique = (xml: string) => {
	const ids = [...xml.matchAll(/<w:sdtPr>\s*<w:id w:val="(-?\d+)"/g)].map((match) => match[1]);
	expect(new Set(ids).size).toBe(ids.length);
	return ids.length;
};

describe('repeating section items in the editor', () => {
	it('adds an item as one undo step with the caret in it, and saves it', async () => {
		const editor = await open(await file(section(item(p('Ada')) + item(p('Bob')))));
		const view = viewOf(editor);
		caretIn(view, 'Ada');
		view.dispatch(view.state.tr.insertText('x'));
		await choose(editor, 'repeating-after');
		expect(texts(view)).toEqual(['xAda', 'xAda', 'Bob', 'After']);
		expect(view.state.selection.$from.index(0)).toBe(1);
		const { xml } = await xmlOf(editor);
		expect(xml.match(/<w15:repeatingSection\b/g)).toHaveLength(1);
		expect(unique(xml)).toBe(4);
		undo(view.state, view.dispatch);
		expect(texts(view)).toEqual(['xAda', 'Bob', 'After']);
		redo(view.state, view.dispatch);
		expect(texts(view)).toEqual(['xAda', 'xAda', 'Bob', 'After']);
		expect(unique((await xmlOf(editor)).xml)).toBe(4);
	});

	it('edits the item that was at the caret when the command was given', async () => {
		const editor = await open(await file(section(item(p('Ada')) + item(p('Bob')))));
		const view = viewOf(editor);
		caretIn(view, 'Bob');
		const done = choose(editor, 'repeating-delete');
		// The edit reads the document's data first: the caret moves meanwhile.
		caretIn(view, 'Ada');
		await done;
		expect(texts(view)).toEqual(['Ada', 'After']);
	});
	it('deletes an item, and gives no command for the last one', async () => {
		const editor = await open(await file(section(item(p('Ada')) + item(p('Bob')))));
		const view = viewOf(editor);
		caretIn(view, 'Ada');
		await choose(editor, 'repeating-delete');
		expect(texts(view)).toEqual(['Bob', 'After']);
		const last = computeMenuItems(menuStateFromView(view, false)).find(
			(entry) => entry.id === 'repeating-delete',
		)!;
		expect(last.disabled).toBe(true);
		expect(last.reason).toBe('A repeating section keeps at least one item.');
		coreOf(editor).inserts.handle({ type: 'repeatingItem', key: 'delete' });
		await vi.waitFor(() => expect(notice(editor)).toBe(last.reason));
		expect(texts(view)).toEqual(['Bob', 'After']);
		undo(view.state, view.dispatch);
		expect((await xmlOf(editor)).xml.match(/<w15:repeatingSectionItem\b/g)).toHaveLength(2);
	});

	it('repeats table rows, and an item that holds a table', async () => {
		const editor = await open(
			await file(
				table(row('Head') + section(item(row('Tea')) + item(row('Milk')))) +
					section(item(p('Intro') + table(row('Inner')) + p('Outro'))),
			),
		);
		const view = viewOf(editor);
		caretIn(view, 'Tea');
		await choose(editor, 'repeating-before');
		expect(view.state.doc.child(0).childCount).toBe(4);
		caretIn(view, 'Inner');
		await choose(editor, 'repeating-after');
		expect(view.state.doc.childCount).toBe(8);
		expect(view.state.doc.child(5).attrs.copiedFrom).toBe(view.state.doc.child(2).attrs.id);
		const { xml } = await xmlOf(editor);
		expect(xml.match(/<w15:repeatingSection\b/g)).toHaveLength(2);
		expect(xml.match(/<w15:repeatingSectionItem\b/g)).toHaveLength(5);
		expect(unique(xml)).toBe(7);
		undo(view.state, view.dispatch);
		undo(view.state, view.dispatch);
		expect((await xmlOf(editor)).xml.match(/<w15:repeatingSectionItem\b/g)).toHaveLength(3);
	});

	it('works in a table cell and in a nested section', async () => {
		const editor = await open(
			await file(
				table(`<w:tr>${cell(section(item(p('In cell'))) + p('tail'))}${cell(p('b'))}</w:tr>`) +
					section(item(p('Outer') + section(item(p('In one')) + item(p('In two'))))),
			),
		);
		const view = viewOf(editor);
		caretIn(view, 'In cell');
		await choose(editor, 'repeating-after');
		caretIn(view, 'In two');
		expect(repeatingItemAt(view.state)!.count).toBe(2);
		await choose(editor, 'repeating-delete');
		expect(texts(view)).toEqual(['In cell', 'In cell', 'tail', 'b', 'Outer', 'In one', 'After']);
		caretIn(view, 'Outer');
		await choose(editor, 'repeating-after');
		expect(texts(view).slice(4)).toEqual(['Outer', 'In one', 'Outer', 'In one', 'After']);
		const { xml } = await xmlOf(editor);
		expect(xml.match(/<w15:repeatingSection\b/g)).toHaveLength(4);
		unique(xml);
	});

	it('keeps every control around an item that typing and adding items changed', async () => {
		const editor = await open(
			await file(section(item(`<w:p>${run('Name: ')}${sdt('<w:text/>', run('Ada'))}</w:p>`))),
		);
		const view = viewOf(editor);
		caretIn(view, 'Name');
		await choose(editor, 'repeating-after');
		expect(texts(view)[1]).toBe('Name: Click or tap here to enter text.');
		const at = view.state.doc.child(0).nodeSize + 1 + 'Name: '.length + 3;
		view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, at)));
		expect(view.someProp('handleTextInput', (f) => f(view, at, at, 'B', () => view.state.tr))).toBe(
			true,
		);
		expect(texts(view)[1]).toBe('Name: B');
		const { xml } = await xmlOf(editor);
		expect(xml).not.toContain('showingPlcHdr');
		expect(unique(xml)).toBe(5);
	});

	it('copies a footnote with its reference, and undoes both at once', async () => {
		const editor = await open(
			await file(
				section(item(`<w:p>${run('Ada')}<w:r><w:footnoteReference w:id="1"/></w:r></w:p>`)),
				{
					'word/footnotes.xml': `<w:footnotes xmlns:w="${W}"><w:footnote w:id="1">${p('Foot')}</w:footnote></w:footnotes>`,
					'word/_rels/document.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/footnotes" Target="footnotes.xml"/></Relationships>`,
				},
			),
		);
		const view = viewOf(editor);
		caretIn(view, 'Ada');
		await choose(editor, 'repeating-after');
		const notes = async () => (await xmlOf(editor, 'word/footnotes.xml')).xml.match(/Foot</g);
		expect(await notes()).toHaveLength(2);
		const { xml } = await xmlOf(editor);
		const references = [...xml.matchAll(/footnoteReference w:id="(\d+)"/g)].map((m) => m[1]);
		expect(new Set(references).size).toBe(2);
		undo(view.state, view.dispatch);
		expect(await notes()).toHaveLength(1);
	});

	it('refuses an item whose data could not follow before it is made, also after other edits', async () => {
		const store = '{11111111-2222-3333-4444-555555555555}';
		const bind = `<w15:dataBinding w:xpath="/people[1]/person" w:storeItemID="${store}"/>`;
		const editor = await open(
			await file(sdt(`${bind}<w15:repeatingSection/>`, item(p('Ada')) + item(p('Bob'))), {
				'customXml/item1.xml':
					'<people xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><person xsi:type="T"/><person/></people>',
				'customXml/itemProps1.xml': `<ds:datastoreItem ds:itemID="${store}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"/>`,
			}),
		);
		const view = viewOf(editor);
		caretIn(view, 'Ada');
		view.dispatch(view.state.tr.insertText('x'));
		await choose(editor, 'repeating-after');
		expect(notice(editor)).toBe('The data bound to this section cannot be kept in step.');
		expect(texts(view)).toEqual(['xAda', 'Bob', 'After']);
	});

	it('says that an empty picture control is locked instead of asking for a file', async () => {
		const editor = await open(await file(p('Photo: ')));
		const view = viewOf(editor);
		coreOf(editor).inserts.handle({ type: 'insertContentControl', value: 'picture' });
		await vi.waitFor(() => expect(selectedPictureControl(view.state)).toBeDefined());
		const { from, node } = view.state.selection as NodeSelection;
		const format = JSON.parse(node.attrs.format);
		format.contentControl.lock = 'contentLocked';
		const locked = view.state.tr.setNodeAttribute(from, 'format', JSON.stringify(format));
		locked.setMeta(CONTROL_EDIT_META, true);
		view.dispatch(locked.setSelection(NodeSelection.create(locked.doc, from)));
		expect(selectedPictureControl(view.state)?.lock).toBe('contentLocked');
		const { inserts } = coreOf(editor);
		const asked = vi.spyOn(inserts.changeInput, 'click').mockImplementation(() => undefined);
		inserts.handle({ type: 'controlPicture' });
		await vi.waitFor(() => expect(notice(editor)).toBe('Contents cannot be edited'));
		expect(asked).not.toHaveBeenCalled();
	});

	it('fills an empty picture control without a revision, and records the next picture', async () => {
		const editor = await open(
			await file(p('Photo: '), {
				'word/settings.xml': `<w:settings xmlns:w="${W}"><w:trackRevisions/></w:settings>`,
				'word/_rels/document.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/settings" Target="settings.xml"/></Relationships>`,
			}),
		);
		const view = viewOf(editor);
		const { inserts } = coreOf(editor);
		inserts.handle({ type: 'insertContentControl', value: 'picture' });
		await vi.waitFor(() => expect(selectedPictureControl(view.state)).toBeDefined());
		const give = async (width: number) => {
			const { doc } = view.state;
			Object.defineProperty(inserts.changeInput, 'files', {
				configurable: true,
				value: [new File([encodePng(width, 4, new Uint8Array(width * 12)).slice()], 'me.png')],
			});
			inserts.changeInput.dispatchEvent(new Event('change'));
			await vi.waitFor(() => expect(view.state.doc).not.toBe(doc));
			return (await xmlOf(editor)).xml;
		};
		const filled = await give(8);
		expect(filled).not.toContain('showingPlcHdr');
		expect(filled.match(/<w:drawing>/g)).toHaveLength(1);
		expect(filled).not.toContain('<w:del ');
		acceptAllChanges(view);
		let at = -1;
		view.state.doc.descendants((node, pos) => {
			if (node.type.name === 'image') at = pos;
		});
		view.dispatch(view.state.tr.setSelection(NodeSelection.create(view.state.doc, at)));
		const changed = await give(6);
		expect(changed.match(/<w:drawing>/g)).toHaveLength(2);
		expect(changed).toContain('<w:del ');
		const ids = [...changed.matchAll(/<w:sdtPr>\s*<w:id w:val="(-?\d+)"/g)].map((m) => m[1]);
		expect(new Set(ids).size).toBe(ids.length);
	});

	it('records no revision of an item while changes are tracked, as Word does', async () => {
		const tracked = () =>
			file(section(item(p('Ada')) + item(p('Bob'))), {
				'word/settings.xml': `<w:settings xmlns:w="${W}"><w:trackRevisions/></w:settings>`,
				'word/_rels/document.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/settings" Target="settings.xml"/></Relationships>`,
			});
		const editor = await open(await tracked());
		expect(coreOf(editor).recordsChanges()).toBe(true);
		const view = viewOf(editor);
		caretIn(view, 'Bob');
		await choose(editor, 'repeating-after');
		expect(texts(view)).toEqual(['Ada', 'Bob', 'Bob', 'After']);
		const untracked = 'Track Changes does not record added or deleted items.';
		expect(notice(editor)).toBe(untracked);
		editor.shadowRoot!.querySelector('.dve-protection-notice')!.remove();
		caretIn(view, 'Ada');
		await choose(editor, 'repeating-delete');
		expect(texts(view)).toEqual(['Bob', 'Bob', 'After']);
		expect(notice(editor)).toBe(untracked);
		const { xml } = await xmlOf(editor);
		expect(xml).not.toMatch(/<w:(ins|del) /);
		expect(coreOf(editor).recordsChanges()).toBe(true);

		const forced = await open(await tracked());
		forced.customization = { forceTrackChanges: true };
		caretIn(viewOf(forced), 'Ada');
		const { doc } = viewOf(forced).state;
		await choose(forced, 'repeating-after');
		expect(notice(forced)).toBe('Turn off Track Changes to add or delete items.');
		expect(viewOf(forced).state.doc).toBe(doc);
	});

	it('copies the comments that are on the item alone, and undoes both at once', async () => {
		const mark = (id: number, kind: string) => `<w:commentRange${kind} w:id="${id}"/>`;
		const reference = (id: number) => `<w:r><w:commentReference w:id="${id}"/></w:r>`;
		const comment = (id: number, text: string) =>
			`<w:comment w:id="${id}" w:author="Ann">${p(text)}</w:comment>`;
		const body =
			sdt(
				'<w15:repeatingSection/>',
				item(
					`<w:p>${mark(0, 'Start')}${run('Ada')}${mark(0, 'End')}${reference(0)}${mark(1, 'Start')}${run(' x')}</w:p>`,
				),
			) + `<w:p>${run('Out')}${mark(1, 'End')}${reference(1)}</w:p>`;
		const editor = await open(
			await file(body, {
				'word/comments.xml': `<w:comments xmlns:w="${W}">${comment(0, 'Mine')}${comment(1, 'Wide')}</w:comments>`,
				'word/_rels/document.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/comments" Target="comments.xml"/></Relationships>`,
			}),
		);
		const view = viewOf(editor);
		caretIn(view, 'Ada');
		await choose(editor, 'repeating-after');
		const counts = async () => {
			const { zip, xml } = await xmlOf(editor);
			const comments = await zip.file('word/comments.xml')!.async('string');
			return [
				comments.match(/Mine</g)?.length,
				comments.match(/Wide</g)?.length,
				xml.match(/<w:commentRangeStart /g)?.length,
			];
		};
		expect(await counts()).toEqual([2, 1, 3]);
		undo(view.state, view.dispatch);
		expect(await counts()).toEqual([1, 1, 2]);
	});

	it('changes nothing in a protected document', async () => {
		const protectedBy = (edit: string) => ({
			'word/settings.xml': `<w:settings xmlns:w="${W}"><w:documentProtection w:edit="${edit}" w:enforcement="1"/></w:settings>`,
			'word/_rels/document.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/settings" Target="settings.xml"/></Relationships>`,
		});
		for (const edit of ['readOnly', 'comments', 'trackedChanges']) {
			const editor = await open(
				await file(section(item(p('Ada')) + item(p('Bob'))), protectedBy(edit)),
			);
			const view = viewOf(editor);
			caretIn(view, 'Ada');
			const { doc } = view.state;
			for (const key of ['after', 'delete'] as const) {
				coreOf(editor).inserts.handle({ type: 'repeatingItem', key });
				await vi.waitFor(() => expect(notice(editor), `${edit} ${key}`).toBeTruthy());
				editor.shadowRoot!.querySelector('.dve-protection-notice')!.remove();
			}
			expect(view.state.doc.eq(doc)).toBe(true);
		}
	});

	it('names the items as the section does and offers nothing when it is fixed', async () => {
		const editor = await open(
			await file(
				section(item(p('Ada')), '<w15:sectionTitle w:val="Person"/>') +
					section(item(p('Fixed')), '<w15:doNotAllowInsertDeleteSection w:val="1"/>'),
			),
		);
		const view = viewOf(editor);
		const rows = () =>
			computeMenuItems(menuStateFromView(view, false)).filter((entry) =>
				entry.id.startsWith('repeating-'),
			);
		caretIn(view, 'Ada');
		expect(rows().map((entry) => entry.text!('en'))).toEqual([
			'Insert Person Before',
			'Insert Person After',
			'Delete Person',
		]);
		caretIn(view, 'Fixed');
		expect(rows().every((entry) => entry.disabled)).toBe(true);
		expect(rows()[0]!.text!('en')).toBe('Insert Item Before');
		caretIn(view, 'After');
		expect(rows()).toEqual([]);
	});

	it('edits the items of a header', async () => {
		const editor = await open(
			await file(
				'',
				{
					'word/header1.xml': `<w:hdr xmlns:w="${W}" xmlns:w15="${W15}">${section(item(p('Head')))}${p('')}</w:hdr>`,
					'word/_rels/document.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId9" Type="${R}/header" Target="header1.xml"/></Relationships>`,
				},
				'<w:sectPr><w:headerReference w:type="default" r:id="rId9"/></w:sectPr>',
			),
		);
		const slot = editor.shadowRoot!.querySelector<HTMLElement>(
			'.dve-header-footer-slot[data-slot="default"]',
		)!;
		slot.dispatchEvent(new MouseEvent('dblclick', { bubbles: true }));
		const view = coreOf(editor).targetView()!;
		expect(view).not.toBe(viewOf(editor));
		caretIn(view, 'Head');
		await choose(editor, 'repeating-after', view);
		expect(texts(view)).toEqual(['Head', 'Head', '']);
		const { xml } = await xmlOf(editor, 'word/header1.xml');
		expect(xml.match(/<w15:repeatingSectionItem\b/g)).toHaveLength(2);
		expect(xml.match(/<w15:repeatingSection\b/g)).toHaveLength(1);
		unique(xml);
	});
});

describe('repeating sections with two co-authors', () => {
	async function pair(bytes: Uint8Array, online: () => boolean = () => true) {
		const hub = createMemoryHub({ filter: online });
		for (const name of ['Ada', 'Bob'])
			sessions.push(
				createCollabSession({
					roomId: 'sections',
					provider: transportProvider({ transport: hub.createTransport('sections') }),
					user: { name },
					heartbeatMs: 0,
					teardown: false,
				}),
			);
		const a = await open(bytes);
		const b = await open(bytes);
		a.startYjsCollaboration(sessions[0]!, { documentId: 'source', initializeIfEmpty: true });
		b.startYjsCollaboration(sessions[1]!, { documentId: 'source' });
		return [a, b] as const;
	}
	it('converges when both add items, and both save the same valid document', async () => {
		const [a, b] = await pair(
			await file(
				section(item(p('Ada') + table(row('Cell')) + p('end')) + item(p('Bob'))) +
					table(section(item(row('Tea')))),
			),
		);
		caretIn(viewOf(a), 'Ada');
		await choose(a, 'repeating-after');
		caretIn(viewOf(b), 'Tea');
		await choose(b, 'repeating-after');
		caretIn(viewOf(b), 'Ada');
		await choose(b, 'repeating-after');
		await vi.waitFor(() => expect(viewOf(a).state.doc.eq(viewOf(b).state.doc)).toBe(true));
		const paragraphs: string[] = [];
		viewOf(a).state.doc.descendants((node) => {
			if (node.isTextblock) paragraphs.push(node.attrs.id);
		});
		expect(new Set(paragraphs).size).toBe(paragraphs.length);
		for (const editor of [a, b]) {
			const { xml } = await xmlOf(editor);
			expect(xml.match(/<w15:repeatingSection\b/g)).toHaveLength(2);
			expect(xml.match(/<w15:repeatingSectionItem\b/g)).toHaveLength(6);
			unique(xml);
		}
		caretIn(viewOf(a), 'Bob');
		await choose(a, 'repeating-delete');
		await vi.waitFor(() => expect(texts(viewOf(b))).not.toContain('Bob'));
	});
	it('gives each of two items added while apart a footnote of its own', async () => {
		let online = true;
		const [a, b] = await pair(
			await file(
				section(item(`<w:p>${run('Ada')}<w:r><w:footnoteReference w:id="1"/></w:r></w:p>`)),
				{
					'word/footnotes.xml': `<w:footnotes xmlns:w="${W}"><w:footnote w:id="1">${p('Foot')}</w:footnote></w:footnotes>`,
					'word/_rels/document.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/footnotes" Target="footnotes.xml"/></Relationships>`,
				},
			),
			() => online,
		);
		online = false;
		for (const editor of [a, b]) {
			caretIn(viewOf(editor), 'Ada');
			await choose(editor, 'repeating-after');
		}
		online = true;
		a.resyncCollaboration();
		b.resyncCollaboration();
		await vi.waitFor(() => expect(viewOf(a).state.doc.eq(viewOf(b).state.doc)).toBe(true));
		for (const editor of [a, b]) {
			const { zip, xml } = await xmlOf(editor);
			const references = [...xml.matchAll(/footnoteReference[^>]* w:id="(\d+)"/g)].map((m) => m[1]);
			expect(new Set(references).size).toBe(3);
			const notes = await zip.file('word/footnotes.xml')!.async('string');
			expect(notes.match(/Foot</g)).toHaveLength(3);
		}
	});
	it('keeps the controls around a table that an older editor wrote without them', async () => {
		const [a, b] = await pair(await file(section(item(table(row('Cell')) + p('end')))));
		const { view, core } = internals(a);
		// What an older client syncs back: the table node without the attribute it does not know.
		view.dispatch(view.state.tr.setNodeAttribute(0, 'outerContentControls', null));
		expect(core.model.blocks[0]!.outerContentControls).toHaveLength(1);
		const { xml } = await xmlOf(b);
		expect(xml.match(/<w15:repeatingSection\b/g)).toHaveLength(1);
		expect(xml.match(/<w:tbl>/g)).toHaveLength(1);
	});
});

describe('inserting the controls', () => {
	const insert = async (editor: DocxEditorElement, value: 'repeatingSection' | 'picture') => {
		const view = viewOf(editor);
		const before = view.state.doc;
		coreOf(editor).inserts.handle({ type: 'insertContentControl', value });
		await vi.waitFor(() => {
			if (view.state.doc === before && !notice(editor)) throw new Error('waiting');
		});
	};
	it('puts the selected paragraphs in a section of one item', async () => {
		const editor = await open(await file(p('One') + p('Two')));
		const view = viewOf(editor);
		view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, 2, 8)));
		await insert(editor, 'repeatingSection');
		expect(repeatingItemAt(view.state)).toMatchObject({ count: 1, fixed: false });
		const { xml } = await xmlOf(editor);
		const inside = xml.slice(xml.indexOf('<w:sdt>'), xml.lastIndexOf('</w:sdt>'));
		expect(inside).toContain('Two');
		expect(inside).not.toContain('After');
		expect(xml.match(/<w15:repeatingSectionItem\b/g)).toHaveLength(1);
		undo(view.state, view.dispatch);
		expect((await xmlOf(editor)).xml).not.toContain('w:sdt');
	});
	it('says that no control goes over several ranges, and changes nothing', async () => {
		const editor = await open(await file(p('One') + p('Two')));
		const view = viewOf(editor);
		const ranges = [
			{ from: 1, to: 4 },
			{ from: 6, to: 9 },
		];
		view.dispatch(view.state.tr.setSelection(matchSelection(view.state.doc, ranges)));
		const { doc } = view.state;
		const refused = async () => {
			await vi.waitFor(() => expect(notice(editor)).toContain('cannot be inserted here'));
			editor.shadowRoot!.querySelector('.dve-protection-notice')!.remove();
			expect(view.state.doc.eq(doc)).toBe(true);
		};
		for (const value of ['repeatingSection', 'picture', 'text'] as const) {
			coreOf(editor).inserts.handle({ type: 'insertContentControl', value });
			await refused();
		}
		void insertPartsAction(coreOf(editor), {
			type: 'quickPart',
			command: { kind: 'property', id: 'title' },
		});
		await refused();
	});
	it('says that a protected form takes no new control', async () => {
		const editor = await open(
			await file(p('One'), {
				'word/settings.xml': `<w:settings xmlns:w="${W}"><w:documentProtection w:edit="forms" w:enforcement="1"/></w:settings>`,
				'word/_rels/document.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/settings" Target="settings.xml"/></Relationships>`,
			}),
		);
		const view = viewOf(editor);
		const { doc } = view.state;
		for (const value of ['picture', 'text'] as const) {
			coreOf(editor).inserts.handle({ type: 'insertContentControl', value });
			await vi.waitFor(() => expect(notice(editor)).toContain('cannot be inserted here'));
			editor.shadowRoot!.querySelector('.dve-protection-notice')!.remove();
			expect(view.state.doc.eq(doc)).toBe(true);
		}
	});
	it('puts table rows in a section', async () => {
		const editor = await open(await file(table(row('r1') + row('r2'))));
		caretIn(viewOf(editor), 'r2');
		const view = viewOf(editor);
		const from = view.state.selection.from;
		view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, from, from + 7)));
		await insert(editor, 'repeatingSection');
		const { xml } = await xmlOf(editor);
		expect(xml).toMatch(/<w:sdtContent><w:tr\b/);
		expect(xml.indexOf('r1')).toBeLessThan(xml.indexOf('<w:sdt>'));
	});
	describe('on a picture in a control', () => {
		/** A picture between `a` and `b` in one rich text control, itself selected. */
		async function pictureIn(lock?: 'contentLocked') {
			const box = sdt('<w:alias w:val="Box"/>', run('ab'));
			const editor = await open(await file(`<w:p>${box}</w:p>`));
			const view = viewOf(editor);
			view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, 2)));
			await insert(editor, 'picture');
			const [control] = controlsOf(view.state.doc.nodeAt(2));
			view.dispatch(
				view.state.tr
					.setNodeAttribute(2, 'format', JSON.stringify({ contentControl: control }))
					.setMeta(CONTROL_EDIT_META, true),
			);
			const [span] = controlSpans(view.state.doc);
			expect(controlSpans(view.state.doc)).toMatchObject([{ from: 1, to: 4 }]);
			if (lock) view.dispatch(updateControlProperties(view.state, span!, { ...control!, lock }));
			expect(view.state.selection).toMatchObject({ from: 2, to: 3 });
			return editor;
		}
		it('keeps that control around both, and undoes', async () => {
			const editor = await pictureIn();
			const view = viewOf(editor);
			const before = view.state.doc;
			await insert(editor, 'picture');
			const { xml } = await xmlOf(editor);
			expect(unique(xml)).toBe(2);
			expect(xml.replace(/\s*\n\s*/g, '')).toMatch(
				/^(?:(?!<w:sdt>).)*<w:sdt>(?:(?!<w:sdt>).)*"Box".*>a<.*<w:sdt>(?:(?!<w:sdt>).)*<w:picture\/>(?:(?!<w:sdt>).)*<w:drawing>.*<\/w:sdt>.*>b<.*<\/w:sdt>/,
			);
			expect(selectedPictureControl(view.state)?.kind).toBe('picture');
			undo(view.state, view.dispatch);
			expect(view.state.doc.eq(before)).toBe(true);
		});
		it('says that its content is locked, and changes nothing', async () => {
			const editor = await pictureIn('contentLocked');
			const before = viewOf(editor).state.doc;
			await insert(editor, 'picture');
			expect(notice(editor)).toBe('A content control cannot be inserted here.');
			expect(viewOf(editor).state.doc).toBe(before);
		});
		it('does not replace a picture whose control may not be deleted', async () => {
			const editor = await open(await file(p('a')));
			const view = viewOf(editor);
			caretIn(view, 'a');
			await insert(editor, 'picture');
			const span = controlSpans(view.state.doc)[0]!;
			view.dispatch(
				updateControlProperties(view.state, span, { ...span.control, lock: 'sdtLocked' }),
			);
			const before = view.state.doc;
			for (const value of ['picture', 'checkbox'] as const) {
				coreOf(editor).inserts.handle({ type: 'insertContentControl', value });
				await vi.waitFor(() => expect(notice(editor)).toBeTruthy());
			}
			expect(view.state.doc).toBe(before);
			expect(unique((await xmlOf(editor)).xml)).toBe(1);
		});
	});

	it('inserts the picture control and fills it, also after it was saved', async () => {
		const editor = await open(await file(p('Photo: ')));
		const view = viewOf(editor);
		view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, 8)));
		await insert(editor, 'picture');
		const { zip, xml } = await xmlOf(editor);
		expect(xml).toMatch(/<w:sdtPr>\s*<w:id w:val="-?\d+"\/>\s*<w:showingPlcHdr\/>\s*<w:picture\/>/);
		expect(xml).toContain('cx="1905000" cy="1905000"');
		expect(zip.file(/word\/media\/.*\.png/)).toHaveLength(1);

		for (const target of [editor, await open(await readBytes(await editor.save()))]) {
			const shown = viewOf(target);
			let at = -1;
			shown.state.doc.descendants((node, pos) => {
				if (node.type.name === 'image') at = pos;
			});
			shown.dispatch(shown.state.tr.setSelection(NodeSelection.create(shown.state.doc, at)));
			const input = coreOf(target).inserts.changeInput;
			const clicked = vi.spyOn(input, 'click').mockImplementation(() => undefined);
			const enter = new KeyboardEvent('keydown', { key: 'Enter', bubbles: true, cancelable: true });
			shown.dom.dispatchEvent(enter);
			expect(clicked).toHaveBeenCalledOnce();
			expect(enter.defaultPrevented).toBe(true);
			Object.defineProperty(input, 'files', {
				configurable: true,
				value: [
					new File([encodePng(8, 4, new Uint8Array(96)).slice()], 'me.png', { type: 'image/png' }),
				],
			});
			const before = shown.state.doc;
			input.dispatchEvent(new Event('change'));
			await vi.waitFor(() => expect(shown.state.doc).not.toBe(before));
			const saved = (await xmlOf(target)).xml;
			expect(saved).not.toContain('showingPlcHdr');
			expect(saved).toContain('<w:picture/>');
			expect(saved.match(/<w:drawing>/g)).toHaveLength(1);
			// The picture is fitted into the control's 200 pixels, as Change Picture fits it.
			expect(saved).toContain('cx="1905000" cy="952500"');
			undo(shown.state, shown.dispatch);
			expect((await xmlOf(target)).xml).toContain('showingPlcHdr');
		}
	});
});

it('draws the plus button only where editing buttons show, and takes it away', async () => {
	const editor = await open(
		await file(section(item(p('Ada')), '<w15:sectionTitle w:val="Person"/>')),
	);
	const { state } = viewOf(editor);
	let visible = true;
	const add = vi.fn();
	const container = document.createElement('div');
	const view = new View(document.createElement('div'), {
		state: EditorState.create({
			doc: state.doc,
			plugins: [
				repeatingItemButtonPlugin({
					container: () => container,
					locale: () => 'en',
					visible: () => visible,
					add,
				}),
			],
		}),
	});
	caretIn(view, 'Ada');
	vi.spyOn(view, 'coordsAtPos').mockReturnValue({ left: 1, right: 1, top: 1, bottom: 9 });
	const button = () => container.querySelector<HTMLButtonElement>('button');
	await vi.waitFor(() => expect(button()?.hidden).toBe(false));
	expect(button()!.getAttribute('aria-label')).toBe('Insert Person After');
	expect(button()!.style.left).toBe('7px');
	// Text that runs from the right ends at its left, where the button then goes.
	// The browser gives the right edge of such a run for the position at its end; jsdom measures none.
	vi.spyOn(view, 'coordsAtPos').mockReturnValue({ left: 120, right: 120, top: 1, bottom: 9 });
	const measured = document.createRange();
	measured.getClientRects = () =>
		[
			{ left: 40, top: -20, bottom: -10 },
			{ left: 90, top: 1, bottom: 9 },
		] as unknown as DOMRectList;
	const ranges = vi.spyOn(document, 'createRange').mockReturnValue(measured);
	// Not an inline style: the editor sees that as a change of its paragraph and draws it again.
	vi.spyOn(window, 'getComputedStyle').mockReturnValue({ direction: 'rtl' } as CSSStyleDeclaration);
	caretIn(view, 'Ada');
	await vi.waitFor(() => expect(button()!.style.left).toBe('66px'));
	ranges.mockRestore();
	button()!.click();
	expect(add).toHaveBeenCalledOnce();
	visible = false;
	caretIn(view, 'Ada');
	await vi.waitFor(() => expect(button()!.hidden).toBe(true));
	caretIn(view, 'After');
	expect(button()).toBeNull();
	caretIn(view, 'Ada');
	view.destroy();
	expect(button()).toBeNull();
});

it('has every string of the commands in English', () => {
	expect(strings.en['Insert {item} Before']).toBe('Insert {item} Before');
});
