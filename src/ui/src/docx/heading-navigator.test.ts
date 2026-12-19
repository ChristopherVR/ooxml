// @vitest-environment jsdom
import { createDocument, type DocumentModel } from 'ooxml-core/docx';
import { EditorState, TextSelection } from 'prosemirror-state';
import { EditorView } from 'prosemirror-view';
import { describe, expect, it, vi } from 'vitest';
import { HeadingNavigator } from './heading-navigator';
import { strings } from './localization-strings';
import { modelToDoc } from './model-adapter';
import { schema } from './schema';

function setup() {
	let model: DocumentModel = {
		...createDocument(),
		blocks: [
			{ type: 'paragraph', id: 'a', style: 'Heading1', runs: [{ text: 'Chapter' }] },
			{ type: 'paragraph', id: 'b', style: 'Child', runs: [{ text: 'Topic' }] },
			{ type: 'paragraph', id: 'body', runs: [{ text: 'Body text' }] },
			{ type: 'paragraph', id: 'c', style: 'Heading1', runs: [{ text: 'Next chapter' }] },
		],
		paragraphStyles: {
			docDefaults: {},
			warnings: [],
			styles: {
				Heading1: { id: 'Heading1', name: 'heading 1', formatting: {} },
				Heading2: { id: 'Heading2', name: 'heading 2', formatting: {} },
				Child: { id: 'Child', name: 'Custom', basedOn: 'Heading2', formatting: {} },
			},
		},
	};
	const view = new EditorView(document.createElement('div'), {
		state: EditorState.create({ schema, doc: modelToDoc(model) }),
	});
	const goTo = vi.fn();
	const close = vi.fn();
	const nav = new HeadingNavigator({ model: () => model, view: () => view, goTo, close });
	document.body.append(nav.element);
	nav.setOpen(true);
	return {
		nav,
		view,
		goTo,
		close,
		setModel: (value: DocumentModel) => {
			model = value;
		},
		model,
		items: () => [...nav.element.querySelectorAll<HTMLElement>('[role=treeitem]')],
	};
}

describe('heading navigation', () => {
	it('resolves inherited headings, excludes body text, collapses descendants and navigates with keys', () => {
		const { nav, view, goTo, items } = setup();
		expect(items().map((item) => item.textContent?.replace('▾', ''))).toEqual([
			'Chapter',
			'Topic',
			'Next chapter',
		]);
		expect(items()[1]!.getAttribute('aria-level')).toBe('2');
		items()[0]!.dispatchEvent(new KeyboardEvent('keydown', { key: 'ArrowLeft', bubbles: true }));
		expect(items()[1]!.hidden).toBe(true);
		items()[0]!.dispatchEvent(new KeyboardEvent('keydown', { key: 'ArrowDown', bubbles: true }));
		expect(document.activeElement).toBe(items()[2]);
		items()[2]!.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }));
		expect(goTo).toHaveBeenCalledWith('c');
		items()[0]!.dispatchEvent(new KeyboardEvent('keydown', { key: 'ArrowRight', bubbles: true }));
		expect(items()[1]!.hidden).toBe(false);
		nav.element.remove();
		view.destroy();
	});
	it('handles Escape once anywhere in the pane without interrupting text composition', () => {
		const { nav, view, close, items } = setup();
		try {
			const stop = nav.element.querySelector<HTMLButtonElement>('.dve-heading-head button')!;
			stop.dispatchEvent(
				new KeyboardEvent('keydown', { key: 'Escape', bubbles: true, isComposing: true }),
			);
			expect(close).not.toHaveBeenCalled();
			for (const target of [stop, items()[0]!]) {
				const key = new KeyboardEvent('keydown', {
					key: 'Escape',
					bubbles: true,
					cancelable: true,
				});
				target.dispatchEvent(key);
				expect(key.defaultPrevented).toBe(true);
			}
			expect(close).toHaveBeenCalledTimes(2);
		} finally {
			nav.element.remove();
			view.destroy();
		}
	});
	it('tracks the selection, refreshed text and locale, and explains an empty outline', () => {
		const { nav, view, setModel, model, items } = setup();
		view.dispatch(
			view.state.tr.setSelection(
				TextSelection.create(view.state.doc, view.state.doc.child(0).nodeSize + 2),
			),
		);
		nav.sync('en');
		expect(items()[1]!.getAttribute('aria-selected')).toBe('true');
		setModel({
			...model,
			blocks: [{ type: 'paragraph', id: 'new', style: 'Heading1', runs: [{ text: 'Changed' }] }],
		});
		nav.sync('fr');
		expect(nav.element.getAttribute('aria-label')).toBe('Volet de navigation');
		expect(items()[0]!.textContent).toBe('Changed');
		setModel({ ...model, blocks: [] });
		nav.sync('en');
		expect(items()).toHaveLength(0);
		expect(nav.element.querySelector('[role=status]')!.textContent).toContain(
			'Apply a heading style',
		);
		nav.element.remove();
		view.destroy();
	});
	it('applies a locale dictionary that arrives after the first sync in that locale', async () => {
		const { nav, view } = setup();
		const { loadEditorStrings } = await import('./localization-strings');
		await loadEditorStrings('fr');
		const french: Partial<Record<string, string>> = strings.fr;
		const saved = french['Navigation pane'];
		try {
			// The editor shows English while another language's dictionary is still loading.
			delete french['Navigation pane'];
			nav.sync('fr');
			expect(nav.element.getAttribute('aria-label')).toBe('Navigation pane');
			french['Navigation pane'] = saved;
			nav.sync('fr');
			expect(nav.element.getAttribute('aria-label')).toBe('Volet de navigation');
		} finally {
			french['Navigation pane'] = saved;
			nav.element.remove();
			view.destroy();
		}
	});
});
