// @vitest-environment jsdom
import { afterEach, beforeAll, beforeEach, describe, expect, it, vi } from 'vitest';

import { registerPptxWebControls } from './index';
import { RIBBON_CONTROL_ICONS } from '../render';
import {
	CONTROL_FACE,
	PATH_FACE,
	attachRibbonOverflow,
	faceIcon,
	reflowRibbon,
} from './ribbon-overflow';

beforeAll(registerPptxWebControls);
afterEach(() => {
	document.body.replaceChildren();
	document.body.removeAttribute('data-pptx-editor-chrome');
});

it.each(Object.entries({ ...CONTROL_FACE, ...PATH_FACE }))(
	'draws a path for the folded %s group (%s)',
	(group, icon) => {
		if (Object.hasOwn(CONTROL_FACE, group)) expect(RIBBON_CONTROL_ICONS[icon]).toBeDefined();
		const paths = [...faceIcon(document, group).querySelectorAll('path')];
		expect(paths.some((path) => /\S/u.test(path.getAttribute('d') ?? ''))).toBe(true);
	},
);

const EXPANDED = 200;
const COLLAPSED = 60;

/** jsdom has no layout: model each group as 200px wide, or 60px once collapsed. */
function content(width: number, ids: string[]): HTMLElement {
	const row = document.createElement('div');
	row.dataset.pptxChrome = 'ribbon-content';
	for (const id of ids) {
		const group = document.createElement('div');
		group.dataset.ribbonGroup = id;
		const body = document.createElement('div');
		const button = document.createElement('button');
		button.textContent = `${id} command`;
		body.append(button);
		const caption = document.createElement('span');
		caption.dataset.pptxChrome = 'ribbon-group-label';
		caption.textContent = id.split('.')[1];
		group.append(body, caption);
		group.getBoundingClientRect = () =>
			({
				width: group.hasAttribute('data-collapsed') ? COLLAPSED : EXPANDED,
				height: 90,
				left: 0,
				bottom: 100,
			}) as DOMRect;
		row.append(group);
	}
	Object.defineProperty(row, 'clientWidth', { configurable: true, get: () => width });
	Object.defineProperty(row, 'scrollWidth', {
		configurable: true,
		get: () =>
			[...row.querySelectorAll('[data-ribbon-group]')].reduce(
				(sum, group) => sum + (group.hasAttribute('data-collapsed') ? COLLAPSED : EXPANDED),
				0,
			),
	});
	document.body.append(row);
	return row;
}

const collapsedIds = (row: HTMLElement) =>
	[...row.querySelectorAll('[data-ribbon-group][data-collapsed]')].map(
		(group) => (group as HTMLElement).dataset.ribbonGroup,
	);

describe('ribbon overflow', () => {
	beforeEach(() => {
		Object.defineProperty(window, 'innerWidth', { configurable: true, value: 1200 });
		// Every viewer marks its root; the collapsed look is scoped to it.
		document.body.setAttribute('data-pptx-editor-chrome', '');
	});

	it('collapses nothing while every group fits', () => {
		const row = content(1000, ['home.clipboard', 'home.slides', 'home.font']);
		expect(reflowRibbon(row)).toStrictEqual([]);
		expect(collapsedIds(row)).toStrictEqual([]);
		expect(row.querySelector('[data-pptx-chrome="ribbon-collapse"]')).toBeNull();
	});

	it('collapses groups from the right, only as many as needed', () => {
		const row = content(560, ['home.clipboard', 'home.slides', 'home.font', 'home.paragraph']);
		// 4 x 200 = 800 > 560: the last two collapse (200 + 200 + 60 + 60 = 520).
		expect(reflowRibbon(row)).toStrictEqual(['home.paragraph', 'home.font']);
		expect(collapsedIds(row)).toStrictEqual(['home.font', 'home.paragraph']);
		const face = row.querySelector<HTMLElement>(
			'[data-ribbon-group="home.paragraph"] > [data-pptx-chrome="ribbon-collapse"]',
		)!;
		expect(face.textContent).toBe('paragraph');
		expect(face.getAttribute('aria-haspopup')).toBe('true');
		expect(face.getAttribute('aria-expanded')).toBe('false');
	});

	it('restores groups when the row grows again', () => {
		const row = content(400, ['home.clipboard', 'home.slides', 'home.font']);
		reflowRibbon(row);
		expect(collapsedIds(row).length).toBeGreaterThan(0);
		Object.defineProperty(row, 'clientWidth', { configurable: true, get: () => 900 });
		reflowRibbon(row);
		expect(collapsedIds(row)).toStrictEqual([]);
	});

	it('moves focus from a command in shadow DOM to the newly folded group', () => {
		const row = content(900, ['insert.links', 'insert.addIns']);
		const group = row.querySelector<HTMLElement>('[data-ribbon-group="insert.addIns"]')!;
		const command = group
			.appendChild(document.createElement('span'))
			.attachShadow({ mode: 'open' });
		command.appendChild(document.createElement('button')).focus();
		expect(reflowRibbon(row)).toStrictEqual([]);
		expect(command.activeElement?.localName).toBe('button');
		Object.defineProperty(row, 'clientWidth', { configurable: true, value: 260 });
		expect(reflowRibbon(row)).toStrictEqual(['insert.addIns']);
		expect(document.activeElement).toBe(
			group.querySelector('[data-pptx-chrome="ribbon-collapse"]'),
		);
	});

	it('collapses contextual Adjust and Size before the formatting controls', () => {
		const row = content(540, [
			'videoFormat.adjust',
			'videoFormat.pictureStyles',
			'videoFormat.arrange',
			'videoFormat.size',
		]);
		expect(reflowRibbon(row)).toStrictEqual(['videoFormat.size', 'videoFormat.adjust']);
	});

	it.each([
		[
			'transitions',
			['transitions.preview', 'transitions.transitionToThisSlide', 'transitions.timing'],
		],
		[
			'view',
			['view.presentationViews', 'view.masterViews', 'view.show', 'view.zoom', 'view.window'],
		],
		['animations', ['animations.preview', 'animations.animation', 'animations.timing']],
	])('collapses the %s tab too, so no group is clipped out of reach', (_tab, ids) => {
		const row = content(ids.length * EXPANDED - 150, ids);
		const collapsed = reflowRibbon(row);
		expect(collapsed.length).toBeGreaterThan(0);
		expect(row.scrollWidth).toBeLessThanOrEqual(row.clientWidth);
		expect(collapsed).toContain(ids.at(-1));
	});

	it('collapses every contextual tab, keeping Picture Format Adjust and Size longest', () => {
		const row = content(720, [
			'pictureFormat.adjust',
			'pictureFormat.pictureStyles',
			'pictureFormat.accessibility',
			'pictureFormat.arrange',
			'pictureFormat.size',
		]);
		expect(reflowRibbon(row)).toStrictEqual([
			'pictureFormat.arrange',
			'pictureFormat.accessibility',
		]);
	});

	it('shrinks the in-ribbon gallery strips before it folds a group', () => {
		const row = content(850, [
			'pictureFormat.adjust',
			'pictureFormat.pictureStyles',
			'pictureFormat.size',
		]);
		// Model a 300px gallery strip in Picture Styles that the strip cap narrows.
		const width = Object.getOwnPropertyDescriptor(row, 'scrollWidth')!.get!;
		Object.defineProperty(row, 'scrollWidth', {
			configurable: true,
			get: () => {
				const cap = Number.parseInt(row.style.getPropertyValue('--office-ribbon-strip-max'), 10);
				return width.call(row) + (Number.isNaN(cap) ? 300 : Math.min(300, cap));
			},
		});
		expect(reflowRibbon(row)).toStrictEqual([]);
		expect(row.style.getPropertyValue('--office-ribbon-strip-max')).toBe('240px');
		// Narrower still, the strips step down to a few tiles before Adjust or Size folds.
		Object.defineProperty(row, 'clientWidth', { configurable: true, get: () => 770 });
		expect(reflowRibbon(row)).toStrictEqual([]);
		expect(row.style.getPropertyValue('--office-ribbon-strip-max')).toBe('160px');
		Object.defineProperty(row, 'clientWidth', { configurable: true, get: () => 2000 });
		reflowRibbon(row);
		expect(row.style.getPropertyValue('--office-ribbon-strip-max')).toBe('');
	});

	it('keeps the SmartArt Design style galleries after Reset and Layouts fold', () => {
		const row = content(540, [
			'smartArtDesign.createGraphic',
			'smartArtDesign.layouts',
			'smartArtDesign.smartArtStyles',
			'smartArtDesign.reset',
		]);
		const collapsed = reflowRibbon(row);
		expect(collapsed[0]).toBe('smartArtDesign.reset');
		expect(collapsed).not.toContain('smartArtDesign.smartArtStyles');
	});

	it('gives each Draw, Transitions and View group its own face artwork', () => {
		const art = (id: string) => faceIcon(document, id).querySelector('path')!.getAttribute('d');
		const layers = art('unknown.group');
		for (const id of [
			'draw.convert',
			'draw.guides',
			'draw.replay',
			'transitions.timing',
			'view.zoom',
		]) {
			expect(art(id), id).not.toBe(layers);
		}
		expect(art('shapeFormat.arrange')).toBe(layers);
		expect(art('tableLayout.cellSize')).toBe(art('pictureFormat.size'));
	});

	it('keeps audio Size expanded when other groups can collapse to make room', () => {
		const row = content(540, [
			'audioFormat.adjust',
			'audioFormat.pictureStyles',
			'audioFormat.arrange',
			'audioFormat.size',
		]);
		expect(reflowRibbon(row)).toStrictEqual(['audioFormat.adjust', 'audioFormat.arrange']);
	});

	it('does not collapse on a phone-width window, where the mobile sheet takes over', () => {
		Object.defineProperty(window, 'innerWidth', { configurable: true, value: 600 });
		const row = content(300, ['home.clipboard', 'home.slides']);
		expect(reflowRibbon(row)).toStrictEqual([]);
	});

	it('leaves a toolbar composed outside the editor chrome scrolling, with no faces', () => {
		document.body.removeAttribute('data-pptx-editor-chrome');
		const row = content(300, ['home.clipboard', 'home.slides', 'home.font']);
		expect(reflowRibbon(row)).toStrictEqual([]);
		expect(collapsedIds(row)).toStrictEqual([]);
		expect(row.querySelector('[data-pptx-chrome="ribbon-collapse"]')).toBeNull();
	});

	it('opens a collapsed group from its face, closes on Escape and on an outside press', async () => {
		vi.useFakeTimers();
		const row = content(260, ['home.clipboard', 'home.slides']);
		const detach = attachRibbonOverflow(row);
		await vi.advanceTimersByTimeAsync(50);
		const group = row.querySelector<HTMLElement>('[data-ribbon-group="home.slides"]')!;
		expect(group.hasAttribute('data-collapsed')).toBeTruthy();
		const face = group.querySelector<HTMLElement>('[data-pptx-chrome="ribbon-collapse"]')!;
		face.click();
		expect(group.hasAttribute('data-open')).toBeTruthy();
		expect(face.getAttribute('aria-expanded')).toBe('true');
		expect(group.style.getPropertyValue('--pptx-collapse-y')).not.toBe('');
		row.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }));
		expect(group.hasAttribute('data-open')).toBeFalsy();
		face.click();
		document.body.dispatchEvent(new Event('pointerdown', { bubbles: true }));
		expect(group.hasAttribute('data-open')).toBeFalsy();
		detach();
		expect(group.hasAttribute('data-collapsed')).toBeFalsy();
		vi.useRealTimers();
	});

	it('closes the popup after a plain command but keeps it for a control with its own menu', async () => {
		vi.useFakeTimers();
		const row = content(260, ['home.clipboard', 'home.slides']);
		const detach = attachRibbonOverflow(row);
		await vi.advanceTimersByTimeAsync(50);
		const group = row.querySelector<HTMLElement>('[data-ribbon-group="home.slides"]')!;
		const command = group.querySelector<HTMLButtonElement>(':scope > div > button')!;
		const face = group.querySelector<HTMLElement>('[data-pptx-chrome="ribbon-collapse"]')!;
		face.click();
		command.setAttribute('aria-haspopup', 'menu');
		command.click();
		expect(group.hasAttribute('data-open')).toBeTruthy();
		command.removeAttribute('aria-haspopup');
		command.click();
		expect(group.hasAttribute('data-open')).toBeFalsy();
		detach();
		vi.useRealTimers();
	});

	it('steps scalable groups large, small, icons before collapsing, lowest priority first', () => {
		const SIZE = { large: 200, small: 120, icons: 80 } as const;
		const row = content(0, []);
		const scaleOf = (group: Element) =>
			((group as HTMLElement).dataset.scale ?? 'large') as keyof typeof SIZE;
		const width = (group: Element) =>
			group.hasAttribute('data-collapsed') ? COLLAPSED : SIZE[scaleOf(group)];
		const specs = [
			['insert.camera', 1, true],
			['insert.links', 3, false],
			['insert.text', 8, false],
		] as const;
		for (const [id, priority, first] of specs) {
			const group = document.createElement('div');
			group.dataset.ribbonGroup = id;
			group.dataset.ribbonScalable = '';
			group.dataset.ribbonPriority = String(priority);
			if (first) {
				group.dataset.ribbonCollapseFirst = '';
			}
			group.getBoundingClientRect = () => ({ width: width(group), height: 90 }) as DOMRect;
			row.append(group);
		}
		let available = 0;
		Object.defineProperty(row, 'clientWidth', { configurable: true, get: () => available });
		Object.defineProperty(row, 'scrollWidth', {
			configurable: true,
			get: () => [...row.querySelectorAll('[data-ribbon-group]')].reduce((s, g) => s + width(g), 0),
		});
		const state = () =>
			[...row.querySelectorAll('[data-ribbon-group]')].map((g) =>
				g.hasAttribute('data-collapsed') ? 'popup' : scaleOf(g),
			);
		available = 600;
		expect(reflowRibbon(row)).toStrictEqual([]);
		expect(state()).toStrictEqual(['large', 'large', 'large']);
		// The group with nothing runnable collapses before any working group shrinks.
		available = 520;
		expect(reflowRibbon(row)).toStrictEqual(['insert.camera']);
		expect(state()).toStrictEqual(['popup', 'large', 'large']);
		// Then the lowest priority group shrinks first, and the highest keeps its large buttons.
		available = 60 + 120 + 200;
		reflowRibbon(row);
		expect(state()).toStrictEqual(['popup', 'small', 'large']);
		available = 60 + 80 + 120;
		reflowRibbon(row);
		expect(state()).toStrictEqual(['popup', 'icons', 'small']);
		// Only when nothing smaller is left does a group become a popup.
		available = 60 + 80 + 80;
		reflowRibbon(row);
		expect(state()).toStrictEqual(['popup', 'icons', 'icons']);
		available = 60 + 60 + 80;
		expect(reflowRibbon(row)).toStrictEqual(['insert.camera', 'insert.links']);
		expect(state()).toStrictEqual(['popup', 'popup', 'icons']);
	});

	it('gives the shared group an icon and leaves its face to the shadow root', () => {
		const row = document.createElement('div');
		const group = document.createElement('pptx-ui-ribbon-group');
		group.dataset.ribbonGroup = 'insert.tables';
		group.setAttribute('label', 'Tables');
		group.getBoundingClientRect = () =>
			({ width: 200, height: 90, left: 0, bottom: 100 }) as DOMRect;
		row.append(group);
		Object.defineProperty(row, 'clientWidth', { configurable: true, get: () => 100 });
		Object.defineProperty(row, 'scrollWidth', {
			configurable: true,
			get: () => (group.hasAttribute('data-collapsed') ? 60 : 200),
		});
		document.body.append(row);
		expect(reflowRibbon(row)).toStrictEqual(['insert.tables']);
		expect(group.getAttribute('icon')).toBe('table');
		expect(group.querySelector('[data-pptx-chrome="ribbon-collapse"]')).toBeNull();
		const face = group.shadowRoot!.querySelector<HTMLButtonElement>('.face')!;
		expect(face.getAttribute('aria-label')).toBe('Tables');
		const toggled = vi.fn();
		row.addEventListener('ribbon-collapse-toggle', toggled);
		face.click();
		expect(toggled).toHaveBeenCalledOnce();
	});
});
