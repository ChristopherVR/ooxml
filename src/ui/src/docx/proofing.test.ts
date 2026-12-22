// @vitest-environment jsdom
import { afterEach, expect, it, vi } from 'vitest';
import { EditorState, TextSelection } from 'prosemirror-state';
import { EditorView } from 'prosemirror-view';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import type { ProofingProviders } from 'ooxml-core/embedding';
import type { OfficeUiProofingDialog } from '../proofing/proofing-dialog';
import type { EditorCore } from './editor-core';
import { runProofing } from './proofing';
import { WORD_PROOFING_DEFAULTS } from './proofing-options';
import { createRibbon } from './ribbon';
import { schema } from './schema';
import { spellingAttributes, syncProofingButtons } from './spelling';

afterEach(() => document.body.replaceChildren());

const text = (value: string, mark?: string, attrs?: object) =>
	schema.text(value, mark ? [schema.marks[mark]!.create(attrs)] : []);
const paragraph = (...content: ProseMirrorNode[]) => schema.nodes.paragraph!.create(null, content);

function editor(blocks: ProseMirrorNode[], proofing: ProofingProviders) {
	const view = new EditorView(document.createElement('div'), {
		state: EditorState.create({ doc: schema.node('doc', null, blocks), schema }),
		handleScrollToSelection: () => true,
	});
	const core = {
		viewOptions: { customization: { proofing } },
		locale: 'en',
		element: document.body,
		targetView: () => view,
	} as unknown as EditorCore;
	return { view, core };
}

const words = (view: EditorView) =>
	view.state.doc.textBetween(0, view.state.doc.content.size, '|', '*');

async function press(label: string) {
	const element = document.querySelector<OfficeUiProofingDialog>('office-ui-proofing-dialog')!;
	for (let turn = 0; turn < 5; turn++) await Promise.resolve();
	await element.updateComplete;
	[...element.shadowRoot!.querySelectorAll<HTMLButtonElement>('button')]
		.find((button) => (button.getAttribute('aria-label') ?? button.textContent!.trim()) === label)!
		.click();
	await element.updateComplete;
}

const spelling = {
	check: async (list: readonly string[]) =>
		Object.fromEntries(list.filter((word) => word === 'teh').map((word) => [word, ['the']])),
};

it('changes every place at once, except runs marked Do not check and deleted text', async () => {
	const { view, core } = editor(
		[
			paragraph(
				text('teh cat '),
				text('teh ', 'runProperties', { props: { noProof: true } }),
				text('teh', 'deletion'),
			),
			paragraph(text('a teh dog')),
		],
		{ spelling },
	);
	const dispatch = vi.spyOn(view, 'dispatch');
	runProofing(core, 'spelling');
	await press('Change All');
	expect(words(view)).toBe('the cat teh teh|a the dog');
	expect(dispatch.mock.calls.filter(([tr]) => tr.docChanged)).toHaveLength(1);
});

it('starts at the caret and goes on after a change', async () => {
	const { view, core } = editor([paragraph(text('teh one')), paragraph(text('teh two teh'))], {
		spelling,
	});
	view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, 12)));
	runProofing(core, 'spelling');
	await press('Change');
	expect(words(view)).toBe('teh one|the two teh');
	await press('Change');
	expect(words(view)).toBe('teh one|the two the');
	await press('Change');
	expect(words(view)).toBe('the one|the two the');
});

it('looks up the word at the caret and replaces only that word', async () => {
	const lookup = vi.fn(async () => ['quick']);
	const { view, core } = editor([paragraph(text('a fast car'))], { thesaurus: { lookup } });
	view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, 5)));
	runProofing(core, 'thesaurus');
	expect(lookup).toHaveBeenCalledWith('fast', expect.anything());
	await press('Replace: quick');
	expect(words(view)).toBe('a quick car');
});

it('disables Thesaurus and Translate with a reason until the host supplies a service', () => {
	const toolbar = createRibbon();
	const button = (label: string) =>
		toolbar.querySelector<HTMLButtonElement>(`button[aria-label="${label}"]`)!;
	syncProofingButtons(toolbar, {}, 'en');
	for (const label of ['Thesaurus', 'Translate']) {
		expect(button(label).disabled).toBe(true);
		expect(button(label).getAttribute('aria-description')).toContain('did not configure');
	}
	syncProofingButtons(toolbar, { thesaurus: { lookup: async () => [] } }, 'en');
	expect(button('Thesaurus').disabled).toBe(false);
	expect(button('Translate').disabled).toBe(true);
});

it('stops marking spelling when the document hides its spelling errors', () => {
	const state = (hideSpellingErrors: boolean) =>
		EditorState.create({ doc: schema.node('doc', { hideSpellingErrors }, [paragraph()]), schema });
	const attributes = spellingAttributes({ ...WORD_PROOFING_DEFAULTS });
	expect(attributes(state(false))).toEqual({ spellcheck: 'true' });
	expect(attributes(state(true))).toEqual({ spellcheck: 'false' });
});
