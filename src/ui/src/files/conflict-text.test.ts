import { WORKBOOK_PLACE_NAMES } from 'ooxml-core/xlsx/collab';
import { terms } from './conflict-strings/en';
import { SUPPORTED_OFFICE_LOCALES } from 'ooxml-core/i18n';
import type { ConflictStrings } from './conflict-strings/en';
import { loadConflictText } from './conflict-text';

const strings: Record<string, () => Promise<ConflictStrings>> = {
	en: () => import('./conflict-strings/en'),
	fr: () => import('./conflict-strings/fr'),
	es: () => import('./conflict-strings/es'),
	de: () => import('./conflict-strings/de'),
	'zh-CN': () => import('./conflict-strings/zh-CN'),
	ja: () => import('./conflict-strings/ja'),
	ko: () => import('./conflict-strings/ko'),
};
const holes = (text: string) => [...new Set(text.match(/\{\w+\}/gu))].sort();

describe('conflict dialog texts', () => {
	it.each([...SUPPORTED_OFFICE_LOCALES])('has every text and place in %s', async (locale) => {
		const english = await strings.en!();
		const { ui, places, terms } = await strings[locale]!();
		expect(Object.keys(ui).sort()).toEqual(Object.keys(english.ui).sort());
		expect(Object.keys(places).sort()).toEqual(Object.keys(english.places).sort());
		expect(Object.keys(terms)).toEqual(Object.keys(english.terms));
		expect(Object.values(terms).filter((term) => !term.trim())).toEqual([]);
		for (const [key, text] of Object.entries(ui)) {
			expect(text.trim() || key, key).not.toBe('');
			expect(holes(text), key).toEqual(holes(english.ui[key as keyof typeof english.ui]));
		}
		for (const [kind, forms] of Object.entries(places)) {
			const isCountable = Array.isArray(english.places[kind as keyof typeof places]);
			expect(Array.isArray(forms), kind).toBe(isCountable);
			if (typeof forms === 'string') continue;
			expect(forms.map(holes), kind).toEqual([[], ['{n}'], ['{n}', '{to}']]);
		}
	});

	it('is translated, not copied from English', async () => {
		const english = await strings.en!();
		for (const locale of SUPPORTED_OFFICE_LOCALES.filter((item) => item !== 'en')) {
			const { ui } = await strings[locale]!();
			const same = Object.entries(ui).filter(
				([key, text]) => text.length > 12 && text === english.ui[key as keyof typeof english.ui],
			);
			expect(same, locale).toEqual([]);
		}
	});

	it('names places and runs from the outside in', async () => {
		const run = [{ kind: 'paragraph', number: 4, to: 7 }] as const;
		const shape = [
			{ kind: 'slide', number: 3 },
			{ kind: 'shape', name: 'Title 1' },
			{ kind: 'text' },
		] as const;
		const named = [{ kind: 'definedName', name: 'Total' }] as const;
		const at = async (locale: string) => {
			const text = await loadConflictText(locale, 'OneDrive');
			return [run, shape, named].map((place) => text.place(place));
		};
		expect(await at('en')).toEqual(['Paragraphs 4 to 7', 'Slide 3, Title 1, Text', 'Name Total']);
		expect(await at('de-AT')).toEqual(['Absätze 4 bis 7', 'Folie 3, Title 1, Text', 'Name Total']);
		expect(await at('zh-CN')).toEqual(['第 4 至 7 段', '幻灯片 3，Title 1，文本', '名称 Total']);
	});

	it('shows cells and sheets by name, and a run of one as one', async () => {
		const { place } = await loadConflictText('en');
		expect(place([{ kind: 'cells', name: 'Sheet1!B4:C9' }])).toBe('Sheet1!B4:C9');
		expect(place([{ kind: 'sheet', name: 'Data' }, { kind: 'filter' }])).toBe('Data, Filter');
		expect(place([{ kind: 'rows', number: 5, to: 5 }])).toBe('Row 5');
		expect(place([{ kind: 'table', number: 2 }, { kind: 'format' }])).toBe('Table 2, Formatting');
	});

	it('translates the names a merger gives to settings and kinds of object', async () => {
		const sheet = { kind: 'sheet', name: 'page setup' } as const;
		const { place } = await loadConflictText('de');
		expect(place([sheet, { kind: 'settings', name: 'page setup' }])).toBe(
			'page setup, Seite einrichten',
		);
		expect(place([{ kind: 'settings', name: 'author' }])).toBe('Autor');
		expect(place([sheet, { kind: 'object', name: 'Slicers' }])).toBe('page setup, Datenschnitte');
		expect(place([sheet, { kind: 'chart', name: 'Sparklines' }])).toBe('page setup, Sparklines');
	});

	it('knows every setting name of a workbook merge', () => {
		expect(WORKBOOK_PLACE_NAMES.filter((name) => !Object.hasOwn(terms, name))).toEqual([]);
	});

	it('puts a term for the name that a part or a property has in the file', async () => {
		const { place } = await loadConflictText('de');
		const names = ['fontTable', 'numbering', 'timing', 'creator', 'presentation'];
		expect(names.map((name) => place([{ kind: 'settings', name }]))).toEqual([
			'Schriftarten',
			'Listen',
			'Animationen',
			'Autor',
			'Foliengröße und -reihenfolge',
		]);
		expect(place([{ kind: 'style', name: 'timing' }])).toBe('Formatvorlage timing');
	});

	it('leaves the names of the document alone', async () => {
		const { place } = await loadConflictText('de');
		const names = [
			{ kind: 'style', name: 'title' },
			{ kind: 'table', name: 'Slicers' },
			{ kind: 'definedName', name: 'theme' },
			{ kind: 'object', name: 'title' },
			{ kind: 'settings', name: 'constructor' },
		] as const;
		expect(names.map((step) => place([step]))).toEqual([
			'Formatvorlage title',
			'Tabelle Slicers',
			'Name theme',
			'Objekt title',
			'Einstellungen constructor',
		]);
	});

	it('uses the storage name, or a neutral one, and falls back to English', async () => {
		expect((await loadConflictText('en', 'OneDrive')).t('changedRemote')).toContain('in OneDrive');
		expect((await loadConflictText('fr')).t('copyHint')).toContain('dans le stockage cloud');
		expect((await loadConflictText('pt-BR')).lang).toBe('en');
	});
});
