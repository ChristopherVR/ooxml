// @vitest-environment jsdom
// The WordArt dialog on WordArt of several paragraphs, as Word can have it.
import { NodeSelection } from 'prosemirror-state';
import { afterEach, describe, expect, it, vi } from 'vitest';
import type { OfficeUiDialog } from '../dialog/dialog';
import { openPackage, packageOf, paragraph, setUpEditors } from './__fixtures__/picture-stories';
import { insertTextBox } from './text-box-commands';

setUpEditors();
afterEach(() => document.body.replaceChildren());

async function edit(change: (dialog: OfficeUiDialog, field: HTMLTextAreaElement) => void) {
	const opened = await openPackage(await packageOf({ body: paragraph(''), bodyRels: '' }));
	const { view, root, core } = opened;
	insertTextBox(view, {
		lines: ['Summer', 'Sale'],
		widthPx: 300,
		heightPx: 120,
		border: false,
		wordArt: { fill: '1769A5' },
	});
	view.state.doc.descendants((node, pos) => {
		if (node.type.name === 'image')
			view.dispatch(view.state.tr.setSelection(NodeSelection.create(view.state.doc, pos)));
	});
	core.inserts.handle({ type: 'insertWordArt' });
	const field = await vi.waitFor(() => {
		const found = root.querySelector<HTMLTextAreaElement>('.office-word-art textarea');
		expect(found).not.toBeNull();
		return found!;
	});
	change(field.closest<OfficeUiDialog>('office-ui-dialog')!, field);
	field
		.closest('office-ui-dialog')!
		.querySelector('office-ui-dialog-footer')!
		.dispatchEvent(new CustomEvent('office-dialog-footer-request', { detail: { id: 'confirm' } }));
	await vi.waitFor(() => expect(root.querySelector('.office-word-art')).toBeNull());
	const { zip } = await opened.save();
	const xml = await zip.file('word/document.xml')!.async('string');
	const box = /<w:txbxContent>([\s\S]*?)<\/w:txbxContent>/.exec(xml)![1]!;
	return {
		box,
		lines: [...box.matchAll(/<w:p>[\s\S]*?<\/w:p>/g)].map(([line]) =>
			[...line.matchAll(/<w:t[^>]*>([^<]*)</g)].map(([, text]) => text).join(''),
		),
	};
}

describe('WordArt of several paragraphs', () => {
	it('keeps its paragraphs when only the look changes', async () => {
		const { box, lines } = await edit((dialog, field) => {
			expect(field.value).toBe('Summer\nSale');
			dialog.querySelectorAll<HTMLButtonElement>('.office-word-art-choices button')[3]!.click();
		});
		expect(lines).toEqual(['Summer', 'Sale']);
		expect(box).not.toContain('1769A5');
	});

	it('writes a paragraph for each line of a changed text', async () => {
		const { lines } = await edit((_dialog, field) => {
			field.value = 'Winter\nSale\nToday';
			field.dispatchEvent(new Event('input'));
		});
		expect(lines).toEqual(['Winter', 'Sale', 'Today']);
	});
});
