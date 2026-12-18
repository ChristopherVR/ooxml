// @vitest-environment jsdom
import { createDocument } from 'ooxml-core/docx';
import { EditorState } from 'prosemirror-state';
import { EditorView } from 'prosemirror-view';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { FormatDialogs } from './format-dialogs';
import { schema } from './schema';

vi.mock('./drop-cap-dialog', () => {
	throw new Error('the module could not be loaded');
});

const views: EditorView[] = [];
afterEach(() => {
	for (const view of views.splice(0)) view.destroy();
	document.body.replaceChildren();
});

describe('a format dialog whose module fails to load', () => {
	it('reports the failure, stays closed and does not open later', async () => {
		const host = document.createElement('div');
		document.body.append(host);
		const view = new EditorView(host, {
			state: EditorState.create({ doc: schema.node('doc', null, schema.node('paragraph')) }),
		});
		views.push(view);
		const reportError = vi.fn();
		const dialogs = new FormatDialogs({
			view: () => view,
			model: () => createDocument(),
			reportError,
		});
		document.body.append(...dialogs.elements);
		dialogs.open('dropCap');
		await vi.waitFor(() => expect(reportError).toHaveBeenCalledTimes(1));
		expect(reportError.mock.calls[0]![0]).toBeInstanceOf(Error);
		expect(dialogs['dialogs'].dropCap.isOpen).toBe(false);
		// Asked again, it tries again and reports again.
		dialogs.open('dropCap');
		await vi.waitFor(() => expect(reportError).toHaveBeenCalledTimes(2));
	});
});
