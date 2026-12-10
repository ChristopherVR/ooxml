// @vitest-environment jsdom
import { describe, expect, it } from 'vitest';
import { createDocument } from 'ooxml-core/docx';
import { EditorState } from 'prosemirror-state';
import { docToModel, modelToDoc } from './model-adapter';
import { createRibbon, type RibbonAction } from './ribbon';
import { syncMultilingualControls } from './multilingual-ribbon';
import { schema } from './schema';
import { ribbonTab } from './test-support';

describe('multilingual editor metadata', () => {
	it('roundtrips script language tags, direct run direction, paragraph direction and Unicode', () => {
		const model = createDocument();
		model.blocks = [
			{
				type: 'paragraph',
				id: 'rtl',
				direction: 'rtl',
				runs: [
					{
						text: 'مرحبا עברית 中文 e\u0301 😀',
						language: 'ar-SA',
						eastAsiaLanguage: 'ja-JP',
						bidiLanguage: 'ar-SA',
						rtl: true,
					},
					{ text: 'explicit off', rtl: false },
				],
			},
		];
		const editorDoc = modelToDoc(model);
		const updated = docToModel(editorDoc, model);
		expect(updated.blocks).toEqual(model.blocks);
		const paragraphDom = schema.nodes.paragraph.spec.toDOM!(
			editorDoc.firstChild!,
		) as unknown as readonly unknown[];
		expect(paragraphDom[1]).toMatchObject({ dir: 'rtl' });
		expect(String((paragraphDom[1] as { style: string }).style)).toContain('direction:rtl');
		expect(String((paragraphDom[1] as { style: string }).style)).not.toContain('text-align:left');
	});

	it('exposes accessible language and direction controls with BCP 47 presets', async () => {
		const ribbon = createRibbon();
		document.body.append(ribbon);
		(await ribbonTab(ribbon, 'review')).click();
		const labels = [
			'Paragraph direction',
			'Text language',
			'East Asian language',
			'Complex script language',
			'Run direction',
		];
		for (const label of labels)
			expect(ribbon.querySelector(`[aria-label="${label}"]`)).toBeTruthy();
		expect(
			[...ribbon.querySelector<HTMLSelectElement>('[aria-label="Text language"]')!.options].some(
				(option) => option.value === 'ar-SA',
			),
		).toBe(true);
		expect(ribbon.querySelector('[aria-label="Find and replace"]')).toBeTruthy();
	});

	it('syncs direction, language, and explicit run RTL values from editor selection', async () => {
		const model = createDocument();
		model.blocks = [
			{
				type: 'paragraph',
				id: 'rtl',
				direction: 'rtl',
				runs: [{ text: 'Arabic', language: 'ar-SA', bidiLanguage: 'ar-SA', rtl: false }],
			},
		];
		const state = EditorState.create({ doc: modelToDoc(model) });
		const ribbon = createRibbon();
		document.body.append(ribbon);
		(await ribbonTab(ribbon, 'review')).click();
		syncMultilingualControls(ribbon, state);
		expect(
			ribbon.querySelector<HTMLSelectElement>('[aria-label="Paragraph direction"]')!.value,
		).toBe('rtl');
		expect(ribbon.querySelector<HTMLSelectElement>('[aria-label="Text language"]')!.value).toBe(
			'ar-SA',
		);
		expect(ribbon.querySelector<HTMLSelectElement>('[aria-label="Run direction"]')!.value).toBe(
			'off',
		);
	});

	it('dispatches typed multilingual and search actions', async () => {
		const ribbon = createRibbon();
		document.body.append(ribbon);
		(await ribbonTab(ribbon, 'review')).click();
		const actions: RibbonAction[] = [];
		ribbon.addEventListener('ribbon-action', (event) =>
			actions.push((event as CustomEvent<RibbonAction>).detail),
		);
		const language = ribbon.querySelector<HTMLSelectElement>('[aria-label="Text language"]')!;
		language.value = 'ar-SA';
		language.dispatchEvent(new Event('change', { bubbles: true }));
		const direction = ribbon.querySelector<HTMLSelectElement>(
			'[aria-label="Paragraph direction"]',
		)!;
		direction.value = 'rtl';
		direction.dispatchEvent(new Event('change', { bubbles: true }));
		ribbon.querySelector<HTMLButtonElement>('[aria-label="Find and replace"]')!.click();
		expect(actions).toContainEqual({ type: 'language', key: 'language', value: 'ar-SA' });
		expect(actions).toContainEqual({ type: 'paragraphDirection', value: 'rtl' });
		expect(actions).toContainEqual({ type: 'search' });
	});

	it('keeps Word language ids out of the custom BCP 47 field', async () => {
		const ribbon = createRibbon();
		document.body.append(ribbon);
		(await ribbonTab(ribbon, 'review')).click();
		const actions: RibbonAction[] = [];
		ribbon.addEventListener('ribbon-action', (event) =>
			actions.push((event as CustomEvent<RibbonAction>).detail),
		);
		const custom = ribbon.querySelector<HTMLInputElement>(
			'[aria-label="Custom text language tag"]',
		)!;
		for (const value of ['0409', 'es-ES_tradnl']) {
			custom.value = value;
			custom.dispatchEvent(new Event('change', { bubbles: true }));
			expect(custom.validationMessage).not.toBe('');
		}
		expect(actions.filter((action) => action.type === 'language')).toEqual([]);
	});

	it('keeps a Word language id through the editor without making it an HTML lang', () => {
		const model = createDocument();
		model.blocks = [
			{
				type: 'paragraph',
				id: 'ids',
				runs: [
					{ text: 'Hola', language: 'es-ES_tradnl' },
					{ text: 'Hello', language: '0409' },
					{ text: 'Hi', language: 'en-GB' },
				],
			},
		];
		const editorDoc = modelToDoc(model);
		expect(docToModel(editorDoc, model).blocks).toEqual(model.blocks);
		const spans: unknown[] = [];
		editorDoc.firstChild!.forEach((node) => {
			const mark = node.marks.find((item) => item.type === schema.marks.language)!;
			spans.push((schema.marks.language.spec.toDOM!(mark, true) as unknown as unknown[])[1]);
		});
		expect(spans).toEqual([
			{ 'data-docx-language': 'es-ES_tradnl' },
			{ 'data-docx-language': '0409' },
			{ lang: 'en-GB' },
		]);
	});
});
