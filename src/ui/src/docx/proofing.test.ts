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
		inlineProofing: {},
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

it('follows the paragraphs a co-author edits, adds and removes', async () => {
	const { view, core } = editor(
		[paragraph(text('teh one')), paragraph(text('teh two')), paragraph(text('teh three'))],
		{ spelling },
	);
	runProofing(core, 'spelling');
	for (let turn = 0; turn < 5; turn++) await Promise.resolve();
	// The first paragraph gets a word before the one shown, the second new text, and one is added.
	view.dispatch(view.state.tr.insertText('new ', 1));
	view.dispatch(view.state.tr.insertText('!', view.state.doc.child(0).nodeSize + 8));
	view.dispatch(view.state.tr.insert(view.state.doc.content.size, paragraph(text('teh four'))));
	await press('Change');
	expect(words(view)).toBe('new teh one|teh two!|teh three|teh four');
	const { shadowRoot } = document.querySelector('office-ui-proofing-dialog')!;
	expect(shadowRoot!.querySelector('[role="status"]')!.textContent).toContain('has changed since');
	for (let turn = 0; turn < 4; turn++) await press('Change');
	expect(words(view)).toBe('new the one|the two!|the three|the four');
});

it('says so when a protected range refuses the change', async () => {
	const { view, core } = editor([paragraph(text('teh one'))], { spelling });
	runProofing(core, 'spelling');
	const dispatch = vi.spyOn(view, 'dispatch').mockImplementation(() => {});
	await press('Change');
	dispatch.mockRestore();
	expect(words(view)).toBe('teh one');
	const { shadowRoot } = document.querySelector('office-ui-proofing-dialog')!;
	expect(shadowRoot!.querySelector('[role="status"]')!.textContent).toContain('has changed since');
});

it.each(['image', 'fieldMarker', 'equation', 'hardBreak'])(
	'never offers to replace a selection that ends in a %s',
	(name) => {
		const atom = schema.nodes[name]!.create();
		const { view, core } = editor([paragraph(text('hello'), atom)], {
			translation: {
				languages: [{ code: 'fr', name: 'French' }],
				translate: async () => 'bonjour',
			},
		});
		const end = view.state.doc.child(0).nodeSize - 1;
		view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, 1, end)));
		const before = view.state.doc;
		runProofing(core, 'translate');
		return press('Translate')
			.then(() => press('Replace'))
			.then(() => expect(view.state.doc).toBe(before));
	},
);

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
	const core = {
		viewOptions: { proofing: { ...WORD_PROOFING_DEFAULTS } },
		inlineProofing: { spells: false },
	};
	const attributes = spellingAttributes(core as unknown as EditorCore);
	expect(attributes(state(false))).toEqual({ spellcheck: 'true' });
	expect(attributes(state(true))).toEqual({ spellcheck: 'false' });
	core.inlineProofing.spells = true;
	// The services of the host mark the text, so the browser does not.
	expect(attributes(state(false))).toEqual({ spellcheck: 'false' });
});
