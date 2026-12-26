// @vitest-environment jsdom
import type { ProofingProviders } from 'ooxml-core/embedding';
import type { PptxElement, TextSegment } from 'ooxml-core/pptx';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

import { resolveCustomization } from './customization/customization-resolve';
import { attachInlineProofing, type InlineProofingOptions } from './inline-proofing';
import { inlineCheckerOf } from './inline-proofing-owners';
import { DEFAULT_VIEWER_OPTIONS, type ViewerProofingOptions } from './options/viewer-options';

/** The highlights a browser keeps for the page, which jsdom does not have. */
const highlights = new Map<string, Set<Range>>();

beforeEach(() => {
	vi.useFakeTimers({ shouldAdvanceTime: true });
	vi.stubGlobal('Highlight', class extends Set<Range> {});
	vi.stubGlobal('CSS', { ...globalThis.CSS, highlights });
	Range.prototype.getBoundingClientRect = () => new DOMRect(10, 20, 30, 10);
	Range.prototype.getClientRects = () =>
		[new DOMRect(10, 20, 30, 10)] as unknown as ReturnType<Range['getClientRects']>;
	document.execCommand = vi.fn((_command: string, _ui?: boolean, value?: string) => {
		const range = document.getSelection()!.getRangeAt(0);
		range.deleteContents();
		range.insertNode(document.createTextNode(value ?? ''));
		return true;
	});
});
afterEach(() => {
	document.body.replaceChildren();
	document.head.querySelectorAll('[data-pptx-proofing-marks]').forEach((style) => style.remove());
	highlights.clear();
	Reflect.deleteProperty(Range.prototype, 'getBoundingClientRect');
	Reflect.deleteProperty(Range.prototype, 'getClientRects');
	Reflect.deleteProperty(document, 'execCommand');
	vi.unstubAllGlobals();
	vi.useRealTimers();
});

const settle = async () => {
	await vi.dynamicImportSettled();
	await vi.advanceTimersByTimeAsync(2_000);
};

function service(more: Partial<ProofingProviders> = {}) {
	const words: string[] = [];
	const proofing: ProofingProviders = {
		asYouType: true,
		spelling: {
			check: async (asked, options) => {
				words.push(...asked.map((word) => `${options?.language}:${word}`));
				return Object.fromEntries(
					asked.filter((word) => word === 'teh' || word === 'wich').map((word) => [word, ['the']]),
				);
			},
		},
		grammar: {
			check: async (passages) =>
				passages.map(({ text }) => {
					const start = text.indexOf('she go');
					return start < 0 ? [] : [{ start, end: start + 6, kind: 'grammar' as const }];
				}),
		},
		...more,
	};
	return { words, proofing };
}

async function open(
	segments: TextSegment[],
	proofing: ProofingProviders,
	options: Partial<ViewerProofingOptions> = {},
) {
	const root = document.createElement('div');
	const editor = document.createElement('div');
	editor.setAttribute('data-inline-editor', '');
	editor.setAttribute('contenteditable', 'true');
	editor.tabIndex = 0;
	editor.spellcheck = true;
	for (const { text, isParagraphBreak } of segments)
		if (isParagraphBreak) editor.append(document.createElement('br'));
		else {
			const span = document.createElement('span');
			span.textContent = text;
			editor.append(span);
		}
	root.append(editor);
	document.body.append(root);
	const element = {
		id: 'box',
		type: 'text',
		text: segments.map(({ text }) => text).join(''),
		textSegments: segments,
	} as unknown as PptxElement;
	const settings: ViewerProofingOptions = {
		...DEFAULT_VIEWER_OPTIONS.proofing,
		checkSpellingAsYouType: true,
		...options,
	};
	const host = { proofing };
	const wiring: InlineProofingOptions = {
		getEditingElement: () => element,
		getDocument: () => 'deck',
		getProviders: () => host.proofing,
		getOptions: () => settings,
		translate: () => 'en',
	};
	const detach = attachInlineProofing(root, wiring);
	document.getSelection()!.setBaseAndExtent(editor, 0, editor, 0);
	editor.focus();
	await settle();
	const marks = (kind: string) =>
		[...(highlights.get(`ooxml-${kind}-mark`) ?? [])].map((range) => range.toString());
	const menu = () =>
		root.querySelector<
			HTMLElement & { state: { label: string; items: { id: string; label: string }[] } }
		>('pptx-ui-context-menu');
	const choose = (id: string) =>
		menu()!.dispatchEvent(new CustomEvent('menu-request', { detail: { id: `proofing:${id}` } }));
	const altF7 = () => {
		const event = new KeyboardEvent('keydown', {
			key: 'F7',
			altKey: true,
			bubbles: true,
			cancelable: true,
		});
		editor.dispatchEvent(event);
		return event;
	};
	return { root, editor, settings, host, marks, menu, choose, altF7, detach };
}

const run = (text: string, style: TextSegment['style'] = {}): TextSegment => ({ text, style });

describe('marks in the text box being edited', () => {
	it('paints findings without touching the text and turns the browser checker off', async () => {
		const { proofing } = service();
		const box = await open([run('teh first, she go')], proofing);
		const before = box.editor.innerHTML;
		expect(box.marks('spelling')).toEqual(['teh']);
		expect(box.marks('grammar')).toEqual(['she go']);
		expect(box.editor.spellcheck).toBe(false);
		expect(box.editor.innerHTML).toBe(before);
		box.detach();
		expect(box.marks('spelling')).toEqual([]);
	});

	it('marks a word split over two runs once, and respects language and no proofing', async () => {
		const { proofing, words } = service({ language: 'en-US', grammar: undefined });
		const box = await open(
			[
				run('t', { bold: true }),
				run('eh '),
				run('wich ', { language: 'de-DE' }),
				run('teh', { noProof: true }),
			],
			proofing,
		);
		expect(box.marks('spelling')).toEqual(['teh', 'wich']);
		expect(words).toEqual(['en-US:teh', 'de-DE:wich']);
		box.detach();
	});

	it.each([
		['the host gave its service for commands only', { asYouType: false }, {}],
		['the reader turned the check off', {}, { checkSpellingAsYouType: false }],
	])('sends nothing when %s', async (_name, more, options) => {
		const { proofing, words } = service(more);
		const box = await open([run('teh')], proofing, options);
		expect(words).toEqual([]);
		expect(highlights.size).toBe(0);
		expect(box.editor.spellcheck).toBe(true);
		box.detach();
	});

	it('leaves words with numbers alone when the reader wants that', async () => {
		const { proofing, words } = service({ grammar: undefined });
		const box = await open([run('teh plan2b')], proofing, { ignoreWordsWithNumbers: true });
		expect(words.map((word) => word.split(':')[1])).toEqual(['teh']);
		box.detach();
	});

	it('stops when the switch goes off while the box is open', async () => {
		const { proofing } = service();
		const box = await open([run('teh')], proofing);
		box.settings.checkSpellingAsYouType = false;
		// The binding writes its switch to the editor.
		box.editor.setAttribute('spellcheck', 'false');
		await settle();
		expect(box.marks('spelling')).toEqual([]);
		box.detach();
	});

	it('sends no field, and nothing of a text its runs do not account for', async () => {
		const { proofing, words } = service({ grammar: undefined });
		const box = await open([run('teh '), { ...run('wich'), fieldType: 'slidenum' }], proofing);
		expect(words.map((word) => word.split(':')[1])).toEqual(['teh']);
		box.detach();
	});

	it('leaves the browser its spelling check when the host has only grammar', async () => {
		const { proofing } = service({ spelling: undefined });
		const box = await open([run('teh first, she go')], proofing);
		expect(box.marks('grammar')).toEqual(['she go']);
		expect(box.editor.spellcheck).toBe(true);
		box.detach();
	});

	it('leaves everything to a browser that cannot draw the marks', async () => {
		vi.spyOn(navigator, 'userAgent', 'get').mockReturnValue(
			'Mozilla/5.0 (Windows NT 10.0; Win64; x64; rv:142.0) Gecko/20100101 Firefox/142.0',
		);
		const { proofing, words } = service();
		const box = await open([run('teh')], proofing);
		vi.restoreAllMocks();
		expect(words).toEqual([]);
		expect(box.editor.spellcheck).toBe(true);
		box.detach();
	});

	it('asks a new service of the host, not the one it took away', async () => {
		const first = service();
		const second = service();
		const box = await open([run('teh')], first.proofing);
		const asked = first.words.length;
		box.host.proofing = second.proofing;
		box.editor.firstChild!.textContent = 'teh wich';
		await settle();
		expect(first.words).toHaveLength(asked);
		expect(second.words.map((word) => word.split(':')[1])).toEqual(['teh', 'wich']);
		box.detach();
	});

	it('shares the words passed over with the Spelling dialog of the same viewer', async () => {
		const { proofing } = service({ grammar: undefined });
		const box = await open([run('teh and teh')], proofing);
		const inside = box.root.appendChild(document.createElement('button'));
		inlineCheckerOf(inside)!.ignoredWords.add('teh');
		box.editor.firstChild!.textContent = 'teh and more teh';
		await settle();
		expect(box.marks('spelling')).toEqual([]);
		box.detach();
		expect(inlineCheckerOf(inside)).toBeUndefined();
	});

	it('selects the next finding with Alt+F7 and applies a suggestion', async () => {
		const { proofing } = service();
		const box = await open([run('a teh')], proofing);
		expect(box.altF7().defaultPrevented).toBe(true);
		expect(document.getSelection()!.toString()).toBe('teh');
		expect(box.menu()!.state.label).toBe('Spelling: teh');
		box.choose('0');
		await settle();
		expect(document.execCommand).toHaveBeenCalledExactlyOnceWith('insertText', false, 'the');
		expect(box.editor.textContent).toBe('a the');
		expect(box.menu()).toBeNull();
		expect(box.marks('spelling')).toEqual([]);
		box.detach();
	});

	it('ignores a word everywhere with Ignore All and then says that nothing is left', async () => {
		const { proofing } = service({ grammar: undefined });
		const box = await open([run('teh and teh')], proofing);
		box.altF7();
		box.choose('ignore-all');
		await settle();
		expect(box.marks('spelling')).toEqual([]);
		box.altF7();
		await settle();
		expect(box.menu()).toBeNull();
		expect(document.querySelector('[role="status"]')!.textContent).toBe(
			'No more errors are marked.',
		);
		box.detach();
	});

	it('opens its menu on a finding and leaves every other right click to the viewer', async () => {
		const { proofing } = service();
		const box = await open([run('teh')], proofing);
		const viewer = vi.fn();
		box.root.addEventListener('contextmenu', viewer);
		const click = (clientX: number) =>
			box.editor.dispatchEvent(
				new MouseEvent('contextmenu', {
					bubbles: true,
					cancelable: true,
					button: 2,
					clientX,
					clientY: 25,
				}),
			);
		click(500);
		expect(viewer).toHaveBeenCalledOnce();
		expect(box.menu()).toBeNull();
		click(15);
		expect(viewer).toHaveBeenCalledOnce();
		expect(box.menu()).not.toBeNull();
		box.detach();
	});
});

describe('the default of Check spelling as you type', () => {
	const KEY = 'proofing.checkSpellingAsYouType';
	it('stays as it is for a host that gave a service for commands', () => {
		const { proofing } = service({ asYouType: false });
		expect(resolveCustomization({ proofing }).defaultSettings).not.toHaveProperty(KEY);
	});
	it('is on for a host that asked for checks while typing, unless it says otherwise', () => {
		const { proofing } = service();
		expect(resolveCustomization({ proofing }).defaultSettings[KEY]).toBe(true);
		const own = resolveCustomization({ proofing, options: { defaults: { [KEY]: false } } });
		expect(own.defaultSettings[KEY]).toBe(false);
	});
});
