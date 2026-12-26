// @vitest-environment happy-dom
/** The Design Ideas pane over one slide: its ideas, picks, undo, other people and a provider. */
import type { PptxElement, PptxSlide } from 'ooxml-core/pptx';
import type { DesignerOptions } from 'ooxml-core/pptx/designer';
import { afterEach, beforeEach, expect, it, vi } from 'vitest';

import type { DesignerView } from '../render/controller/designer-controller';
import { BODY_SLOT_ATTRIBUTE } from '../render/editor-chrome/chrome-state';
import { startDesignerSession, type DesignerSession } from './designer-session';

const text = (id: string, placeholderType: string, words: string, y: number): PptxElement => ({
	type: 'text',
	id,
	x: 100,
	y,
	width: 1080,
	height: 140,
	text: words,
	textStyle: { fontSize: 32, color: '#000000' },
	textSegments: [{ text: words, style: { fontSize: 32, color: '#000000' } }],
	placeholderType,
});
const slideOf = (id: string, words: string): PptxSlide =>
	({
		id,
		slideNumber: 1,
		elements: [text(`${id}-title`, 'title', words, 60), text(`${id}-sub`, 'body', 'A plan', 260)],
	}) as PptxSlide;

let root: HTMLElement;
let view: DesignerView;
let options: DesignerOptions | undefined;
let session: DesignerSession;
const close = vi.fn();
const apply = vi.fn((slideId: string, elements: PptxElement[]) => {
	view = { ...view, slide: { ...view.slide!, id: slideId, elements } };
});

function start(): void {
	session = startDesignerSession(
		{
			root: () => root,
			view: () => view,
			options: () => options,
			locale: () => 'en',
			translate: (key) => key,
			apply,
		},
		close,
	);
}
const pane = () => root.querySelector('pptx-ui-designer-pane')!;
const ideas = () => [...pane().shadowRoot!.querySelectorAll<HTMLElement>('[role="option"]')];
const applied = () => ideas().filter((idea) => idea.getAttribute('aria-selected') === 'true');
const said = () => pane().shadowRoot!.textContent;
const change = (next: Partial<DesignerView>): void => {
	view = { ...view, ...next };
	session.update();
};
const settled = () => vi.waitFor(() => expect(pane().view?.isBusy).toBe(false), 4_000);

beforeEach(() => {
	apply.mockClear();
	close.mockClear();
	options = undefined;
	root = document.body.appendChild(document.createElement('div'));
	view = {
		slide: slideOf('one', 'Coast walks'),
		templates: [],
		slideCount: 2,
		canvasSize: { width: 1280, height: 720 },
		themeColorMap: {
			accent1: '4472C4',
			lt1: 'FFFFFF',
			dk1: '000000',
			bg1: 'FFFFFF',
			tx1: '000000',
		},
		canEdit: true,
		isShared: false,
	};
});
afterEach(() => {
	session.end();
	root.remove();
});

it('applies a pick, replaces it by the next and knows the slide again after an undo', async () => {
	const before = view.slide!;
	start();
	await vi.waitFor(() => expect(ideas().length).toBeGreaterThan(1));
	ideas()[0]!.click();
	expect(apply).toHaveBeenCalledTimes(1);
	await vi.waitFor(() => expect(applied()).toEqual([ideas()[0]]));
	const first = view.slide!;

	ideas()[1]!.click();
	expect(apply).toHaveBeenCalledTimes(2);
	await vi.waitFor(() => expect(applied()).toEqual([ideas()[1]]));
	// Made from the slide as it was: the additions of the first pick are gone.
	const kept = new Set(before.elements.map(({ id }) => id));
	const own = (slide: PptxSlide) =>
		slide.elements.filter(({ id }) => !kept.has(id)).map(({ id }) => id);
	expect(own(view.slide!).filter((id) => own(first).includes(id))).toEqual([]);

	change({ slide: structuredClone(first) });
	await vi.waitFor(() => expect(applied()).toEqual([ideas()[0]]));
	change({ slide: structuredClone(before) });
	await vi.waitFor(() => expect(applied()).toEqual([]));
	// The one that is on the slide already does nothing.
	change({ slide: first });
	await vi.waitFor(() => expect(applied()).toHaveLength(1));
	applied()[0]!.click();
	expect(apply).toHaveBeenCalledTimes(2);
});

it('puts no text on a shape that only the layout draws', async () => {
	const edge = {
		type: 'shape',
		id: 'layout-edge',
		x: 0,
		y: 0,
		width: 95,
		height: 720,
		shapeStyle: { fillColor: '#101010' },
	} as PptxElement;
	view = { ...view, templates: [edge] };
	const own = new Set(view.slide!.elements.map(({ id }) => id));
	start();
	await settled();
	expect(ideas().length).toBeGreaterThan(0);
	for (let index = 0; index < ideas().length; index += 1) {
		ideas()[index]!.click();
		const { elements } = view.slide!;
		const areas = elements.filter(({ id }) => !own.has(id));
		for (const element of elements.filter(({ id }) => own.has(id))) {
			const isOnArea = areas.some(
				(area) => area.x <= element.x && area.x + area.width >= element.x + element.width,
			);
			if (!isOnArea) expect(element.x).toBeGreaterThanOrEqual(edge.width);
		}
	}
	expect(apply).toHaveBeenCalledTimes(ideas().length);
});

it('keeps what is on offer during an edit, and applies a pick made meanwhile to the new text', async () => {
	start();
	await vi.waitFor(() => expect(ideas().length).toBeGreaterThan(1));
	change({ slide: slideOf('one', 'Coast walks in spring') });
	await vi.waitFor(() => expect(pane().view?.isBusy).toBe(true));
	expect(ideas().length).toBeGreaterThan(1);
	ideas()[0]!.click();
	expect(apply).not.toHaveBeenCalled();
	await vi.waitFor(() => expect(apply).toHaveBeenCalledTimes(1), 4_000);
	expect(JSON.stringify(apply.mock.calls[0]![1])).toContain('Coast walks in spring');
});

it('offers nothing on a slide that is read-only or that somebody else is on', async () => {
	start();
	await vi.waitFor(() => expect(ideas().length).toBeGreaterThan(1));
	change({ isShared: true });
	await vi.waitFor(() => expect(ideas()).toEqual([]));
	expect(said()).toContain('Someone else is on this slide.');
	change({ isShared: false, canEdit: false });
	await vi.waitFor(() => expect(said()).toContain('cannot be edited'));
	change({ canEdit: true });
	await vi.waitFor(() => expect(ideas().length).toBeGreaterThan(1));
});

it('says why a slide gets no ideas', async () => {
	view.slide = { ...view.slide!, elements: [] };
	start();
	await vi.waitFor(() => expect(said()).toContain('Add a title'), 4_000);
});

it('tells who gets the text, adds the ideas of the provider and says when it fails', async () => {
	const suggest = vi.fn(async ({ elements }: { elements: readonly { id: string }[] }) => [
		{
			family: 'provider' as const,
			variant: 'x',
			place: elements.map(({ id }, index) => ({
				elementId: id,
				x: 80,
				y: 60 + index * 300,
				width: 1100,
				height: 240,
			})),
		},
	]);
	options = { provider: { name: 'Contoso', suggest }, hasOnlyProviderIdeas: true };
	start();
	await vi.waitFor(() => expect(ideas()).toHaveLength(1), 4_000);
	expect(said()).toContain('The text of this slide is sent to Contoso.');
	expect(suggest).toHaveBeenCalledTimes(1);

	suggest.mockRejectedValueOnce(new Error('offline'));
	change({ slide: slideOf('two', 'Another slide') });
	await vi.waitFor(() => expect(said()).toContain('Contoso did not answer.'), 4_000);
	// Back on the first slide nothing is asked again.
	change({ slide: slideOf('one', 'Coast walks') });
	await settled();
	expect(ideas()).toHaveLength(1);
	expect(suggest).toHaveBeenCalledTimes(2);
});

it('ends the request to the provider when the slide changes', async () => {
	const signals: AbortSignal[] = [];
	options = {
		provider: {
			name: 'Contoso',
			suggest: (_request, { signal }) => {
				signals.push(signal);
				return new Promise(() => {});
			},
		},
	};
	start();
	await vi.waitFor(() => expect(signals).toHaveLength(1), 4_000);
	expect(signals[0]!.aborted).toBe(false);
	change({ slide: slideOf('two', 'Another slide') });
	expect(signals[0]!.aborted).toBe(true);
});

it('moves through the ideas with the keyboard and gives the focus back', async () => {
	const opener = root.appendChild(document.createElement('button'));
	opener.focus();
	start();
	await vi.waitFor(() => expect(ideas().length).toBeGreaterThan(1));
	const focused = () => pane().shadowRoot!.activeElement;
	await vi.waitFor(() => expect(focused()?.tagName).toBe('H2'));
	const press = (key: string) =>
		focused()!.dispatchEvent(new KeyboardEvent('keydown', { key, bubbles: true, composed: true }));
	ideas()[0]!.focus();
	press('ArrowDown');
	await vi.waitFor(() => expect(focused()).toBe(ideas()[1]));
	expect(
		ideas()
			.map((idea) => idea.tabIndex)
			.filter((index) => index === 0),
	).toHaveLength(1);
	press('Enter');
	expect(apply).toHaveBeenCalledTimes(1);
	pane().shadowRoot!.querySelector<HTMLElement>('.close')!.click();
	expect(close).toHaveBeenCalledTimes(1);
	session.end();
	expect(root.querySelector('pptx-ui-designer-pane')).toBeNull();
	expect(document.activeElement).toBe(opener);
});

/** A provider that puts each element at the left, below the one before. */
const place = async ({ elements }: { elements: readonly { id: string }[] }) => [
	{
		family: 'provider' as const,
		variant: 'x',
		place: elements.map(({ id }, index) => ({
			elementId: id,
			x: 80,
			y: 60 + index * 300,
			width: 1100,
			height: 240,
		})),
	},
];

it('is not back when its texts arrive after it was closed', async () => {
	start();
	session.end();
	await new Promise((resolve) => setTimeout(resolve, 50));
	expect(pane()).toBeNull();
});

it('knows an idea again after a save wrote its markup into the slide', async () => {
	start();
	await vi.waitFor(() => expect(ideas().length).toBeGreaterThan(1));
	ideas()[0]!.click();
	const saved = view.slide!.elements.map((element, index) => ({
		...element,
		shapeId: String(index + 2),
		rawXml: { 'p:spPr': {} },
	}));
	change({ slide: { ...view.slide!, elements: saved } });
	await vi.waitFor(() => expect(applied()).toEqual([ideas()[0]]));
	expect(pane().view?.isBusy).toBe(false);
});

it('asks a provider once, although the host writes its options anew for every render', async () => {
	const suggest = vi.fn(place);
	const fresh = () => ({ provider: { name: 'Contoso', suggest }, hasOnlyProviderIdeas: true });
	options = fresh();
	start();
	await vi.waitFor(() => expect(ideas()).toHaveLength(1), 4_000);
	ideas()[0]!.click();
	for (let render = 0; render < 3; render += 1) {
		options = fresh();
		session.update();
	}
	await vi.waitFor(() => expect(applied()).toHaveLength(1));
	expect(suggest).toHaveBeenCalledTimes(1);
});

it('shows more without asking the provider twice, and its ideas after all of ours', async () => {
	let answer: () => void = () => {};
	const suggest = vi.fn(
		async (request: Parameters<typeof place>[0], _options: { signal: AbortSignal }) => {
			await new Promise<void>((resolve) => (answer = resolve));
			return place(request);
		},
	);
	options = { provider: { name: 'Contoso', suggest } };
	// A list has more ideas than the pane shows at first.
	const [title, body] = view.slide!.elements as [PptxElement, PptxElement];
	const list = ['Plan the walk', 'Pack water', 'Meet at ten'];
	const textSegments = list.flatMap((words, index) => [
		...(index ? [{ text: '\n', isParagraphBreak: true, style: {} }] : []),
		{ text: words, style: { fontSize: 32 } },
	]);
	const elements = [title, { ...body, height: 380, text: list.join('\n'), textSegments }];
	view = { ...view, slideCount: 1, slide: { ...view.slide!, elements: elements as PptxElement[] } };
	start();
	// Asked after our ideas are drawn, and a diagram's first drawing loads code.
	await vi.waitFor(() => expect(suggest).toHaveBeenCalledTimes(1), 20_000);
	const more = () => pane().shadowRoot!.querySelector<HTMLElement>('.more');
	await vi.waitFor(() => expect(more()).not.toBeNull(), 4_000);
	const ours = ideas().length;
	more()!.click();
	await vi.waitFor(() => expect(ideas().length).toBeGreaterThan(ours));
	const all = ideas().length;
	answer();
	await vi.waitFor(() => expect(ideas()).toHaveLength(all + 1), 4_000);
	expect(suggest).toHaveBeenCalledTimes(1);
	expect(suggest.mock.calls[0]![1].signal.aborted).toBe(false);
});

it('ends the search when the answer of a provider cannot be read', async () => {
	const plan = {
		get family(): never {
			throw new Error('hostile');
		},
	};
	options = {
		provider: { name: 'Contoso', suggest: async () => [plan as never] },
		hasOnlyProviderIdeas: true,
	};
	start();
	await settled();
	expect(ideas()).toEqual([]);
});

it('leaves a slide alone when the user writes on before a pick is ready', async () => {
	start();
	await vi.waitFor(() => expect(ideas().length).toBeGreaterThan(1));
	change({ slide: slideOf('one', 'Coast walks in spring') });
	ideas()[0]!.click();
	const field = root.appendChild(document.createElement('textarea'));
	field.focus();
	await settled();
	expect(ideas().length).toBeGreaterThan(1);
	expect(apply).not.toHaveBeenCalled();
});

it('keeps the focus in the pane when the idea that had it is gone', async () => {
	start();
	await vi.waitFor(() => expect(ideas().length).toBeGreaterThan(1));
	ideas()[1]!.focus();
	change({ slide: { ...view.slide!, elements: [] } });
	await vi.waitFor(() => expect(ideas()).toEqual([]), 4_000);
	expect(pane().shadowRoot!.activeElement?.tagName).toBe('H2');
});

it('makes room for another pane also after the viewer built its body anew', async () => {
	const build = () => {
		const body = document.createElement('div');
		body.setAttribute('data-pptx-chrome', 'body');
		root.replaceChildren(body);
		return body;
	};
	build();
	start();
	await vi.waitFor(() => expect(ideas().length).toBeGreaterThan(1));
	const body = build();
	session.update();
	expect(pane().parentElement).toBe(body);
	const other = document.createElement('div');
	other.setAttribute(BODY_SLOT_ATTRIBUTE, 'pane');
	body.append(other);
	await vi.waitFor(() => expect(close).toHaveBeenCalledTimes(1));
});
