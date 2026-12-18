// @vitest-environment jsdom
import { createDocument } from 'ooxml-core/docx';
import { EditorState } from 'prosemirror-state';
import { EditorView } from 'prosemirror-view';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { FormatDialogs } from './format-dialogs';
import { openLoaded } from './format-dialogs.test-util';
import { schema } from './schema';

const views: EditorView[] = [];
afterEach(() => {
	for (const view of views.splice(0)) view.destroy();
	document.body.replaceChildren();
});

function setup(reportError?: (error: Error) => void) {
	const host = document.createElement('div');
	document.body.append(host);
	const view = new EditorView(host, {
		state: EditorState.create({
			doc: schema.node('doc', null, schema.node('paragraph', null, schema.text('text'))),
		}),
	});
	views.push(view);
	const dialogs = new FormatDialogs({
		view: () => view,
		model: () => createDocument(),
		...(reportError ? { reportError } : {}),
	});
	document.body.append(...dialogs.elements);
	return dialogs;
}

describe('format dialogs load on first open', () => {
	it('builds nothing until a dialog is opened, then opens it', async () => {
		const dialogs = setup();
		expect(dialogs.elements.every((element) => element.childElementCount === 0)).toBe(true);
		expect(dialogs.list.every((dialog) => !dialog.isOpen)).toBe(true);
		dialogs.open('zoom');
		// Counts as open at once, while its module loads.
		expect(dialogs.list.filter((dialog) => dialog.isOpen)).toHaveLength(1);
		await openLoaded(dialogs, 'zoom');
		expect(dialogs['dialogs'].zoom.isOpen).toBe(true);
		expect(dialogs.list.filter((dialog) => dialog.isOpen)).toHaveLength(1);
	});

	it('opens a dialog once however often it is asked while it loads', async () => {
		const dialogs = setup();
		dialogs.open('paragraph');
		dialogs.open('paragraph');
		dialogs.open('paragraph');
		await openLoaded(dialogs, 'paragraph');
		expect(dialogs['dialogs'].paragraph.element.childElementCount).toBe(1);
		expect(dialogs.list.filter((dialog) => dialog.isOpen)).toHaveLength(1);
	});

	it('does not open a dialog closed before its module arrives', async () => {
		const dialogs = setup();
		dialogs.open('columns');
		dialogs.closeAll();
		expect(dialogs.list.some((dialog) => dialog.isOpen)).toBe(false);
		await vi.waitFor(() => expect(dialogs['dialogs'].columns.element.childElementCount).toBe(1));
		expect(dialogs.list.some((dialog) => dialog.isOpen)).toBe(false);
	});

	it('switches to the dialog asked for last while another one loads', async () => {
		const dialogs = setup();
		dialogs.open('bookmark');
		await openLoaded(dialogs, 'caption');
		expect(dialogs['dialogs'].caption.isOpen).toBe(true);
		expect(dialogs['dialogs'].bookmark.isOpen).toBe(false);
	});

	it('keeps the locale chosen before the module loaded', async () => {
		const dialogs = setup();
		dialogs.setLocale('de');
		await openLoaded(dialogs, 'font');
		const heading = (
			dialogs['dialogs'].font.element.firstElementChild as HTMLElement & {
				heading: string;
			}
		).heading;
		expect(heading).toBe('Schriftart');
	});
});
