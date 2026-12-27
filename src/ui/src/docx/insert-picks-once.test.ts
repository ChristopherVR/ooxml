// @vitest-environment jsdom
import { createDocument } from 'ooxml-core/docx';
import { EditorState } from 'prosemirror-state';
import { EditorView } from 'prosemirror-view';
import { afterEach, expect, it, vi } from 'vitest';
import { InsertController } from './insert-controller';
import { pickOfficeSymbol } from './insert-pickers';
import { schema } from './schema';

vi.mock('./insert-pickers', () => ({
	pickOfficeSymbol: vi.fn(async () => '§'),
	pickOfficeIcon: vi.fn(async () => []),
}));

vi.mock('./body-fields', () => {
	throw new Error('the module could not be loaded');
});

const views: EditorView[] = [];
afterEach(() => {
	for (const view of views.splice(0)) view.destroy();
	document.body.replaceChildren();
	vi.clearAllMocks();
});

function mount() {
	const host = document.createElement('div');
	const toolbar = document.createElement('div');
	document.body.append(host, toolbar);
	const view = new EditorView(host, {
		state: EditorState.create({ doc: schema.node('doc', null, schema.node('paragraph')) }),
	});
	views.push(view);
	// The editor's own answers, so a failed load must not be taken for what was loaded.
	const reportError = vi.fn(() => true);
	const inserts = new InsertController({
		view: () => view,
		model: () => createDocument(),
		toolbar: () => toolbar,
		contentWidth: () => 600,
		reportError,
	} as unknown as ConstructorParameters<typeof InsertController>[0]);
	return { view, inserts, reportError };
}

it('opens one symbol picker when the command is clicked twice while it loads', async () => {
	const { view, inserts } = mount();
	inserts.handle({ type: 'openSymbolGallery' });
	inserts.handle({ type: 'openSymbolGallery' });
	await vi.waitFor(() => expect(view.state.doc.textContent).toBe('§'));
	expect(pickOfficeSymbol).toHaveBeenCalledTimes(1);
});

it('reports a field update whose code does not load, and does not reject', async () => {
	const { view, inserts, reportError } = mount();
	await expect(inserts.updateFields(view)).resolves.toBeUndefined();
	expect(reportError).toHaveBeenCalledTimes(1);
});
