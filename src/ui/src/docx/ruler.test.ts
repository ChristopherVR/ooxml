// @vitest-environment jsdom
import { createDocument } from 'ooxml-core/docx';
import { EditorState } from 'prosemirror-state';
import { EditorView } from 'prosemirror-view';
import { afterEach, beforeAll, describe, expect, it, vi } from 'vitest';
import { createRibbon } from './ribbon';
import {
	createRuler,
	createVerticalRuler,
	markerChange,
	markerPositions,
	updateRuler,
	updateVerticalRuler,
	verticalMarkerChange,
	type RulerGeometry,
} from './ruler';
import { printedRulerPage } from './ruler-page';
import { rulerGeometry, syncRuler } from './ruler-sync';
import { schema } from './schema';
import { registerOfficeUi } from '../index';

beforeAll(() => registerOfficeUi());
afterEach(() => vi.restoreAllMocks());

const geometry = (over: Partial<RulerGeometry> = {}): RulerGeometry => ({
	pageWidth: 816,
	marginLeft: 96,
	marginRight: 96,
	indentLeft: 0,
	indentRight: 0,
	firstLine: 0,
	...over,
});

describe('ruler geometry', () => {
	it('places the markers from the margins and the paragraph indents', () => {
		expect(markerPositions(geometry())).toEqual({ firstLine: 96, left: 96, right: 720 });
		expect(markerPositions(geometry({ indentLeft: 48, indentRight: 24, firstLine: 24 }))).toEqual({
			firstLine: 168,
			left: 144,
			right: 696,
		});
		expect(markerPositions(geometry({ indentLeft: 48, firstLine: -48 })).firstLine).toBe(96);
	});
});

const marker = (ruler: HTMLElement, name: string) =>
	ruler.shadowRoot!.querySelector<HTMLElement>(`[data-marker="${name}"]`)!;

describe('ruler element', () => {
	it('is the shared ruler, sized to the page, with shaded margins and a zoom', () => {
		const ruler = createRuler();
		document.body.append(ruler);
		updateRuler(ruler, geometry({ indentLeft: 48 }), 1.5);
		expect(ruler.localName).toBe('office-ui-ruler');
		expect(ruler.classList.contains('dve-ruler')).toBe(true);
		expect(ruler.getAttribute('aria-label')).toBe('Ruler');
		expect(ruler.style.width).toBe('816px');
		expect(ruler.style.getPropertyValue('zoom')).toBe('1.5');
		const bands = ruler.shadowRoot!.querySelectorAll<HTMLElement>('.margin');
		expect([...bands].map((band) => band.style.width)).toEqual(['96px', '96px']);
		expect(marker(ruler, 'left').style.left).toBe('144px');
		ruler.remove();
	});
});

describe('ruler sync', () => {
	function editor(attrs: Record<string, unknown>) {
		const doc = schema.node('doc', { pageWidth: 816, marginLeft: 96, marginRight: 96 }, [
			schema.nodes.paragraph!.create({ id: 'p', ...attrs }, schema.text('text')),
		]);
		return new EditorView(document.createElement('div'), {
			state: EditorState.create({ doc, schema }),
		});
	}

	it("reads the caret paragraph's indents, hanging indent included", () => {
		const view = editor({ indentLeftTwips: 720, hangingTwips: 360, indentRightTwips: 150 });
		expect(rulerGeometry(view, createDocument())).toEqual({
			pageWidth: 816,
			marginLeft: 96,
			marginRight: 96,
			indentLeft: 48,
			indentRight: 10,
			firstLine: -24,
		});
	});

	const rect = (element: HTMLElement, left: number, width: number) =>
		vi.spyOn(element, 'getBoundingClientRect').mockReturnValue(new DOMRect(left, 0, width, 100));

	function surface() {
		const canvas = document.createElement('main');
		const paper = document.createElement('div');
		const ruler = createRuler();
		canvas.append(ruler, paper);
		document.body.append(canvas);
		Object.defineProperty(canvas, 'clientWidth', { value: 700 });
		canvas.style.paddingLeft = canvas.style.paddingRight = '50px';
		rect(canvas, 20, 700);
		return { canvas, paper, ruler, model: createDocument() };
	}

	it('draws the document page of the continuous surface', () => {
		const { canvas, paper, ruler, model } = surface();
		syncRuler({ ruler, paper, view: editor({ indentLeftTwips: 720 }), model });
		expect(marker(ruler, 'left').style.left).toBe('144px');
		expect(ruler.style.width).toBe('816px');
		canvas.remove();
	});

	it("lies over the caret's printed page, wherever the canvas put and scrolled it", () => {
		const { canvas, paper, ruler, model } = surface();
		const element = canvas.appendChild(document.createElement('div'));
		// A landscape page at half size, 40px left of the canvas's content after scrolling by 90.
		rect(element, 30, 528);
		canvas.scrollLeft = 90;
		paper.style.setProperty('--dve-zoom', '0.5');
		const page = { element, pageWidth: 1056, marginLeft: 192, marginRight: 48 };
		const asked: unknown[] = [];
		let found: typeof page | undefined = page;
		const sync = () =>
			syncRuler({
				ruler,
				paper,
				view: editor({}),
				model,
				printed: {
					pageOf: (id, offset, section) => (asked.push([id, offset, section]), found),
					section: 1,
				},
			});
		sync();
		expect(asked).toEqual([['p', 0, 1]]);
		expect(ruler.style.width).toBe('1056px');
		expect(marker(ruler, 'left').style.left).toBe('192px');
		expect(marker(ruler, 'right').style.left).toBe('1008px');
		// (30 - 20 - 50 + 90) / 0.5, and the rest of the 600px content width.
		expect(ruler.style.marginLeft).toBe('100px');
		expect(ruler.style.marginRight).toBe('44px');
		// A paragraph typed a moment ago is not laid out yet: the ruler stays where it is.
		found = undefined;
		sync();
		expect(ruler.style.width).toBe('1056px');
		canvas.remove();
	});

	it('uses the margins of a continuous section that shares its page', () => {
		const column = (xPx: number, widthPx: number, sectionIndex?: number) => ({
			xPx,
			widthPx,
			blocks: [],
			...(sectionIndex !== undefined && { sectionIndex }),
		});
		const page = {
			index: 0,
			sectionIndex: 0,
			pageInSection: 0,
			widthPx: 816,
			heightPx: 1056,
			marginTopPx: 96,
			marginRightPx: 96,
			marginBottomPx: 96,
			marginLeftPx: 96,
			columns: [column(0, 624, 0), column(-48, 300, 1), column(300, 276, 1)],
		};
		const own = {
			pageWidth: 816,
			marginLeft: 96,
			marginRight: 96,
			pageHeight: 1056,
			marginTop: 96,
			marginBottom: 96,
		};
		expect(printedRulerPage(page)).toEqual(own);
		expect(printedRulerPage(page, 0)).toEqual(own);
		expect(printedRulerPage(page, 1)).toEqual({
			pageWidth: 816,
			marginLeft: 48,
			marginRight: 144,
			pageHeight: 1056,
			marginTop: 96,
			marginBottom: 96,
			bands: [{ start: 348, width: 48, kind: 'gutter' }],
		});
		expect(printedRulerPage(page, 2)).toEqual(own);
	});

	it('has a View button that emits the toggle', () => {
		const ribbon = createRibbon();
		const seen: unknown[] = [];
		ribbon.addEventListener('ribbon-action', (event) => seen.push((event as CustomEvent).detail));
		ribbon.querySelector<HTMLButtonElement>('button[aria-label="Ruler"]')!.click();
		expect(seen).toEqual([{ type: 'ruler' }]);
	});
});

describe('ruler dragging', () => {
	it('turns a dragged marker into indent changes snapped to sixteenths of an inch', () => {
		expect(markerChange('left', 96 + 48, geometry())).toEqual({ leftInches: 0.5 });
		expect(markerChange('left', 10, geometry())).toEqual({ leftInches: 0 });
		expect(markerChange('right', 720 - 97, geometry())).toEqual({ rightInches: 1.0 });
		expect(markerChange('right', 900, geometry())).toEqual({ rightInches: 0 });
		expect(markerChange('first-line', 96 + 24, geometry())).toEqual({
			special: 'firstLine',
			specialInches: 0.25,
		});
		expect(markerChange('first-line', 96 - 24, geometry({ indentLeft: 48 }))).toEqual({
			special: 'hanging',
			specialInches: 0.75,
		});
		expect(markerChange('first-line', 96, geometry())).toEqual({
			special: 'none',
			specialInches: 0,
		});
	});

	it('previews while dragging and reports one change on release', () => {
		const changes: unknown[] = [];
		const ruler = createRuler((change) => changes.push(change));
		document.body.append(ruler);
		updateRuler(ruler, geometry(), 1);
		const handle = marker(ruler, 'left');
		const fire = (type: string, clientX: number) =>
			handle.dispatchEvent(new MouseEvent(type, { clientX, bubbles: true, button: 0 }));
		fire('pointerdown', 96);
		fire('pointermove', 144);
		expect(marker(ruler, 'left').style.left).toBe('144px');
		expect(changes).toEqual([]);
		fire('pointerup', 144);
		expect(changes).toEqual([{ leftInches: 0.5 }]);
		ruler.remove();
	});

	it('turns dragged margin handles into margin changes snapped to sixteenths and clamped to minimum body width', () => {
		expect(markerChange('margin-left', 144, geometry())).toEqual({ marginLeftInches: 1.5 });
		expect(markerChange('margin-left', -20, geometry())).toEqual({ marginLeftInches: 0 });
		// Cannot push left margin closer than 0.5 in (48 px) from the right margin (720 px).
		expect(markerChange('margin-left', 750, geometry())).toEqual({ marginLeftInches: 7 });
		expect(markerChange('margin-right', 816 - 144, geometry())).toEqual({
			marginRightInches: 1.5,
		});
		expect(markerChange('margin-right', 900, geometry())).toEqual({ marginRightInches: 0 });
		expect(markerChange('margin-right', 100, geometry())).toEqual({ marginRightInches: 7 });
	});

	it('previews margin bands and indent markers while dragging a margin edge and commits once', () => {
		const changes: unknown[] = [];
		const ruler = createRuler((change) => changes.push(change));
		document.body.append(ruler);
		updateRuler(ruler, geometry({ indentLeft: 24 }), 1);
		const handle = marker(ruler, 'margin-left');
		expect(handle.classList.contains('margin-edge')).toBe(true);
		const fire = (type: string, clientX: number) =>
			handle.dispatchEvent(new MouseEvent(type, { clientX, bubbles: true, button: 0 }));
		fire('pointerdown', 96);
		fire('pointermove', 144);
		const startBand = ruler.shadowRoot!.querySelector<HTMLElement>('[data-margin="start"]')!;
		expect(startBand.style.width).toBe('144px');
		expect(marker(ruler, 'left').style.left).toBe('168px');
		expect(changes).toEqual([]);
		fire('pointerup', 144);
		expect(changes).toEqual([{ marginLeftInches: 1.5 }]);
		ruler.remove();
	});

	it('draws a vertical ruler in Print Layout and drags top and bottom margins', () => {
		const vGeometry = { pageHeight: 1056, marginTop: 96, marginBottom: 96 };
		expect(verticalMarkerChange('margin-top', 144, vGeometry)).toEqual({ marginTopInches: 1.5 });
		expect(verticalMarkerChange('margin-top', -10, vGeometry)).toEqual({ marginTopInches: 0 });
		expect(verticalMarkerChange('margin-top', 1000, vGeometry)).toEqual({ marginTopInches: 9.5 });
		expect(verticalMarkerChange('margin-bottom', 1056 - 144, vGeometry)).toEqual({
			marginBottomInches: 1.5,
		});

		const changes: unknown[] = [];
		const vRuler = createVerticalRuler((change) => changes.push(change));
		document.body.append(vRuler);
		updateVerticalRuler(vRuler, vGeometry, 1);
		expect(vRuler.getAttribute('orientation')).toBe('vertical');
		expect(vRuler.style.height).toBe('1056px');
		const handle = marker(vRuler, 'margin-top');
		const fire = (type: string, clientY: number) =>
			handle.dispatchEvent(new MouseEvent(type, { clientY, bubbles: true, button: 0 }));
		fire('pointerdown', 96);
		fire('pointermove', 144);
		const startBand = vRuler.shadowRoot!.querySelector<HTMLElement>('[data-margin="start"]')!;
		expect(startBand.style.height).toBe('144px');
		expect(changes).toEqual([]);
		fire('pointerup', 144);
		expect(changes).toEqual([{ marginTopInches: 1.5 }]);
		vRuler.remove();
	});

	it('displays and drags paragraph tab stops on the horizontal ruler', () => {
		const tabGeometry = geometry({
			tabStops: [
				{ position: 96, align: 'left' },
				{ position: 288, align: 'right' },
			],
		});
		expect(markerChange('tab-0', 96 + 144, tabGeometry)).toEqual({
			tabStop: { index: 0, positionInches: 1.5 },
		});
		expect(markerChange('tab-1', 0, tabGeometry)).toEqual({
			tabStop: { index: 1, positionInches: 0 },
		});

		const changes: unknown[] = [];
		const ruler = createRuler((change) => changes.push(change));
		document.body.append(ruler);
		updateRuler(ruler, tabGeometry, 1);
		const tabHandle = marker(ruler, 'tab-0');
		expect(tabHandle.classList.contains('tab')).toBe(true);
		expect(tabHandle.style.left).toBe('192px');
		const fire = (type: string, clientX: number) =>
			tabHandle.dispatchEvent(new MouseEvent(type, { clientX, bubbles: true, button: 0 }));
		fire('pointerdown', 192);
		fire('pointermove', 240);
		expect(marker(ruler, 'tab-0').style.left).toBe('240px');
		expect(changes).toEqual([]);
		fire('pointerup', 240);
		expect(changes).toEqual([{ tabStop: { index: 0, positionInches: 1.5 } }]);
		ruler.remove();
	});

	it('renders multi-column gutters and table cell bounds on the horizontal ruler', () => {
		const twoColPage = {
			index: 0,
			sectionIndex: 0,
			pageInSection: 0,
			widthPx: 816,
			heightPx: 1056,
			marginTopPx: 96,
			marginRightPx: 96,
			marginBottomPx: 96,
			marginLeftPx: 96,
			columns: [
				{ xPx: 0, widthPx: 288, blocks: [] },
				{ xPx: 336, widthPx: 288, blocks: [] },
			],
		};
		const pageMetrics = printedRulerPage(twoColPage);
		expect(pageMetrics.bands).toEqual([{ start: 384, width: 48, kind: 'gutter' }]);

		const ruler = createRuler();
		document.body.append(ruler);
		updateRuler(
			ruler,
			geometry({
				bands: [
					{ start: 384, width: 48, kind: 'gutter' },
					{ start: 298, width: 4, kind: 'cell' },
				],
			}),
			1,
		);
		const gutter = ruler.shadowRoot!.querySelector<HTMLElement>('[data-band="gutter"]')!;
		const cell = ruler.shadowRoot!.querySelector<HTMLElement>('[data-band="cell"]')!;
		expect(gutter.style.left).toBe('384px');
		expect(gutter.style.width).toBe('48px');
		expect(cell.style.left).toBe('298px');
		expect(cell.style.width).toBe('4px');
		ruler.remove();
	});
});
