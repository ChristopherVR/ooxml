import { afterEach, describe, expect, it } from 'vitest';
import type { DocumentModel } from 'ooxml-core/docx';
import css from './styles/print.css?raw';
import { attachPrintStoryEditing, type PrintStoryHost } from './print-story-editing';
import { HEADER_FOOTER_CUES } from './print-story-cues';
import { resolveWordCustomization } from './customization';
import type { EditorLocale } from './localization';

afterEach(() => document.body.replaceChildren());

/** A Print Layout page as the page decorator leaves it: geometry in data attributes, both stories. */
function sheet(index: number, slot = 'default', sectionIndex = 0): HTMLElement {
	const page = document.createElement('div');
	page.className = 'dve-print-page';
	page.style.height = '1056px';
	Object.assign(page.dataset, {
		pageIndex: String(index),
		sectionIndex: String(sectionIndex),
		headerFooterSlot: slot,
		marginTop: '96',
		marginBottom: '96',
		marginLeft: '72',
		marginRight: '72',
		headerDistance: '48',
		footerDistance: '48',
	});
	const header = document.createElement('div');
	header.className = 'dve-print-header';
	// A tall header: it ends below the top margin (48 + 80 = 128).
	Object.assign(header.style, { top: '48px', height: '80px' });
	const footer = document.createElement('div');
	footer.className = 'dve-print-footer';
	Object.assign(footer.style, { bottom: '48px', height: '20px' });
	page.append(header, footer);
	return page;
}

function setup(options: { cues: boolean; model?: DocumentModel; locale?: EditorLocale }) {
	const pages = document.createElement('div');
	pages.className = 'dve-print-pages';
	pages.classList.toggle(HEADER_FOOTER_CUES, options.cues);
	pages.append(sheet(0, 'first'), sheet(1));
	document.body.append(pages);
	let closed: (() => void) | undefined;
	const host: PrintStoryHost = {
		pages,
		parts: {
			editOnPage: (story) => {
				closed = story.closed;
				return true;
			},
			closeOpenStory: () => closed?.(),
		},
		model: () => options.model ?? ({ blocks: [] } as unknown as DocumentModel),
		printActive: () => true,
		holdLayout: () => {},
		locale: () => options.locale ?? 'en',
	};
	const detach = attachPrintStoryEditing(host);
	const open = (page: number, clientY = 10) => {
		const target = pages.querySelectorAll('.dve-print-page')[page]!;
		target
			.querySelector('.dve-print-header')!
			.dispatchEvent(new MouseEvent('dblclick', { bubbles: true, clientY }));
	};
	return { pages, open, close: () => closed?.(), detach };
}

const cues = (root: ParentNode) =>
	[...root.querySelectorAll<HTMLElement>('.dve-print-story-cue')].map((cue) => ({
		kind: cue.dataset.kind,
		top: cue.style.top,
		label: cue.textContent,
		active: cue.hasAttribute('data-active'),
	}));

describe('customization.headerFooterCues', () => {
	it('is off unless the host asks for it', () => {
		expect(resolveWordCustomization().headerFooterCues).toBe(false);
		expect(resolveWordCustomization({ headerFooterCues: true }).headerFooterCues).toBe(true);
	});

	it('marks every page with a dashed line and a tab naming its story while one is open', () => {
		const { pages, open, close } = setup({ cues: true });
		open(0);
		const [first, second] = pages.querySelectorAll('.dve-print-page');
		// The header line is past the top margin when the header is taller; the footer line at
		// the bottom margin (1056 - 96) when the footer fits in it.
		expect(cues(first!)).toEqual([
			{ kind: 'header', top: '128px', label: 'First page header', active: true },
			{ kind: 'footer', top: '960px', label: 'First page footer', active: false },
		]);
		expect(cues(second!)).toEqual([
			{ kind: 'header', top: '128px', label: 'Header', active: false },
			{ kind: 'footer', top: '960px', label: 'Footer', active: false },
		]);
		close();
		expect(cues(pages)).toEqual([]);
	});

	it('leaves the floating drawings of the open story to its editor', () => {
		const { pages, open, close } = setup({ cues: false });
		const float = (story?: string) => {
			const element = document.createElement('div');
			element.className = 'dve-print-float';
			if (story) element.dataset.story = story;
			pages.firstElementChild!.append(element);
			return element;
		};
		const [header, footer, body] = [float('header'), float('footer'), float()];
		open(0);
		expect(header!.style.visibility).toBe('hidden');
		expect([footer!.style.visibility, body!.style.visibility]).toEqual(['', '']);
		close();
		expect(header!.style.visibility).toBe('');
	});

	it('marks pages Print Layout draws while the story is open', async () => {
		const { pages, open } = setup({ cues: true });
		open(1);
		pages.append(sheet(2));
		await Promise.resolve();
		expect(cues(pages.lastElementChild!)).toHaveLength(2);
	});

	it('names the section when the document has several, in the interface language', () => {
		const model = { blocks: [], sections: [{}, {}] } as unknown as DocumentModel;
		const { pages, open } = setup({ cues: true, model, locale: 'fr' });
		open(0);
		expect(cues(pages.firstElementChild!).map((cue) => cue.label)).toEqual([
			'En-tête de première page -Section 1-',
			'Pied de page de première page -Section 1-',
		]);
	});

	it('follows the option turned on and off while a story is open, until it closes', async () => {
		const { pages, open, close } = setup({ cues: false });
		const settle = () => new Promise((resolve) => setTimeout(resolve));
		open(0);
		expect(cues(pages)).toEqual([]);
		// applyViewOptions toggles the class at runtime.
		pages.classList.add(HEADER_FOOTER_CUES);
		await settle();
		expect(cues(pages)).toHaveLength(4);
		expect(cues(pages.firstElementChild!)[0]).toMatchObject({ active: true });
		pages.classList.remove(HEADER_FOOTER_CUES);
		await settle();
		expect(cues(pages)).toEqual([]);
		// A page drawn (scrolling) while the option is off stays unmarked, then is marked with
		// the others when it is turned back on.
		pages.append(sheet(2));
		await settle();
		expect(cues(pages)).toEqual([]);
		pages.classList.add(HEADER_FOOTER_CUES);
		await settle();
		expect(cues(pages)).toHaveLength(6);
		// A page redrawn in place is marked again.
		pages.lastElementChild!.replaceWith(sheet(2));
		await settle();
		expect(cues(pages.lastElementChild!)).toHaveLength(2);
		close();
		expect(cues(pages)).toEqual([]);
		// Once the story is closed, the option draws nothing until one is opened again.
		pages.classList.remove(HEADER_FOOTER_CUES);
		pages.classList.add(HEADER_FOOTER_CUES);
		await settle();
		expect(cues(pages)).toEqual([]);
	});

	it('draws nothing without the option', () => {
		const { pages, open } = setup({ cues: false });
		open(0);
		expect(pages.classList.contains('dve-print-story-editing')).toBe(true);
		expect(cues(pages)).toEqual([]);
	});
});

describe('header and footer cue styles', () => {
	const uncommented = css.replace(/\/\*[\s\S]*?\*\//g, '');
	const block = (media: string) =>
		[...uncommented.matchAll(new RegExp(`@media ${media}\\s*\\{([\\s\\S]*?)\\n\\}`, 'g'))]
			.map((match) => match[1]!)
			.join('\n');

	it('fades headers, footers and their floating pictures on screen only', () => {
		const screen = block('screen');
		expect(screen).toMatch(
			/\.dve-print-header-footer-cues:not\(\.dve-print-story-editing\)\s*:is\(\.dve-print-header, \.dve-print-footer, \.dve-print-float\[data-story\]\)\s*\{\s*opacity: 0\.5;/,
		);
		expect(block('print')).not.toMatch(/dve-print-header-footer-cues/);
	});

	it('never prints the cues', () => {
		expect(block('print')).toMatch(/\.dve-print-story-cue\s*\{\s*display: none !important;/);
	});
});
