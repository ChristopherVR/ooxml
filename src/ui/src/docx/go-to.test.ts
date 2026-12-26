// @vitest-environment jsdom
import { createDocument } from 'ooxml-core/docx';
import { EditorState, NodeSelection, TextSelection } from 'prosemirror-state';
import { EditorView } from 'prosemirror-view';
import { afterEach, beforeAll, describe, expect, it } from 'vitest';
import { bookmarkRanges, bookmarkSelection } from './bookmark-commands';
import { goToTarget, goToTargets, selectNextObject } from './go-to';
import { openGoToPanel } from './go-to-panel';
import { createRibbon } from './ribbon';
import { schema } from './schema';
import { TableCellSelection } from './table-cell-selection';

beforeAll(() => {
	// jsdom has no layout; ProseMirror asks the DOM range for rectangles when it scrolls.
	const rects = { length: 0, item: () => null, [Symbol.iterator]: function* () {} };
	Object.assign(Range.prototype, {
		getClientRects: () => rects,
		getBoundingClientRect: () => ({ top: 0, left: 0, right: 0, bottom: 0, width: 0, height: 0 }),
	});
});

afterEach(() => (document.body.innerHTML = ''));

const model = createDocument();

function editor() {
	const image = (altText: string | null = null) =>
		schema.nodes.image!.create({
			partName: 'word/media/a.png',
			altText,
			widthPx: 10,
			heightPx: 10,
		});
	const cell = schema.nodes.tableCell!.create(
		{},
		schema.nodes.paragraph!.create({ id: 'c' }, schema.text('Cell text')),
	);
	const doc = schema.node('doc', null, [
		schema.nodes.paragraph!.create({ id: 'h1', style: 'Heading1' }, schema.text('Introduction')),
		schema.nodes.paragraph!.create({ id: 'body', bookmarks: ['Intro', '_Toc123'] }, [
			schema.text('Body '),
			image('A chart'),
			schema.text(' more'),
		]),
		schema.nodes.paragraph!.create({ id: 'h2', style: 'Heading2' }, schema.text('Details')),
		schema.nodes.table!.create({ id: 't' }, schema.nodes.tableRow!.create({}, cell)),
		schema.nodes.paragraph!.create({ id: 'end' }, [image()]),
	]);
	const host = document.createElement('div');
	document.body.append(host);
	return new EditorView(host, { state: EditorState.create({ doc, schema }) });
}

describe('goToTargets', () => {
	it('lists headings by style, indented by level', () => {
		const view = editor();
		const labels = goToTargets(view.state.doc, model, 'heading').map((t) => t.label);
		expect(labels).toEqual(['Introduction', '  Details']);
	});

	it("lists user bookmarks but not Word's hidden ones", () => {
		expect(goToTargets(editor().state.doc, model, 'bookmark').map((t) => t.label)).toEqual([
			'Intro',
		]);
	});

	it('selects the bookmarked text when it goes to a bookmark', () => {
		const doc = schema.node('doc', null, [
			schema.nodes.paragraph!.create(
				{
					id: 'p',
					bookmarks: ['Word'],
					bookmarkAnchors: [
						{ name: 'Word', edge: 'start', offset: 6 },
						{ name: 'Word', edge: 'end', offset: 11 },
					],
				},
				schema.text('Hello world here'),
			),
		]);
		const host = document.createElement('div');
		document.body.append(host);
		const view = new EditorView(host, { state: EditorState.create({ doc, schema }) });
		const [target] = goToTargets(view.state.doc, model, 'bookmark');
		expect(goToTarget(view, target!)).toBe(true);
		const { from, to } = view.state.selection;
		expect(view.state.doc.textBetween(from, to)).toBe('world');
		view.destroy();
	});

	it('selects the column cells when going to a table-column bookmark', () => {
		const cell = (id: string, text: string, attrs: Record<string, unknown> = {}) =>
			schema.nodes.tableCell!.create(
				null,
				schema.nodes.paragraph!.create({ id, ...attrs }, schema.text(text)),
			);
		const doc = schema.node('doc', null, [
			schema.nodes.table!.create({ id: 't1' }, [
				schema.nodes.tableRow!.create(null, [
					cell('a1', 'A1'),
					cell('b1', 'B1', {
						bookmarks: ['ColMid'],
						bookmarkAnchors: [
							{ name: 'ColMid', edge: 'start', offset: 0, colFirst: 1, colLast: 1 },
						],
					}),
					cell('c1', 'C1'),
				]),
				schema.nodes.tableRow!.create(null, [
					cell('a2', 'A2'),
					cell('b2', 'B2', {
						bookmarkAnchors: [{ name: 'ColMid', edge: 'end', offset: 2 }],
					}),
					cell('c2', 'C2'),
				]),
				schema.nodes.tableRow!.create(null, [cell('a3', 'A3'), cell('b3', 'B3'), cell('c3', 'C3')]),
			]),
		]);
		const host = document.createElement('div');
		document.body.append(host);
		const view = new EditorView(host, { state: EditorState.create({ doc, schema }) });
		const [target] = goToTargets(view.state.doc, model, 'bookmark');
		expect(target).toMatchObject({ label: 'ColMid', colFirst: 1, colLast: 1 });
		expect(goToTarget(view, target!)).toBe(true);
		expect(view.state.selection).toBeInstanceOf(TableCellSelection);
		const selected = view.state.selection.ranges.map(({ $from, $to }) =>
			view.state.doc.textBetween($from.pos, $to.pos),
		);
		expect(selected).toEqual(['B1', 'B2']);
		view.destroy();
	});

	// Word 16.0.20625: the cells `Bookmark.Select` selects for each table (`w:colFirst="1"`).
	it('counts the columns of a bookmark by the cells of its first row', () => {
		const cell = (text: string, attrs: Record<string, unknown> = {}, anchors: object[] = []) =>
			schema.nodes.tableCell!.create(
				attrs,
				schema.nodes.paragraph!.create({ id: text, bookmarkAnchors: anchors }, schema.text(text)),
			);
		const row = (cells: ReturnType<typeof cell>[], properties: object | null = null) =>
			schema.nodes.tableRow!.create({ properties }, cells);
		const start = [{ name: 'Col', edge: 'start', offset: 0, colFirst: 1, colLast: 1 }];
		const end = (offset: number) => [{ name: 'Col', edge: 'end', offset }];
		const selected = (rows: ReturnType<typeof row>[]) => {
			const doc = schema.node('doc', null, [schema.nodes.table!.create({ id: 't1' }, rows)]);
			const range = bookmarkRanges(doc)[0]!;
			return bookmarkSelection(doc, range).ranges.map(({ $from, $to }) =>
				doc.textBetween($from.pos, $to.pos),
			);
		};
		// A first cell over two grid columns: the second cell is over the third.
		expect(
			selected([
				row([cell('A1', { colspan: 2 }, start), cell('B1'), cell('C1')]),
				row([cell('A2'), cell('B2'), cell('C2'), cell('D2')]),
				row([cell('A3'), cell('B3', { colspan: 2 }), cell('C3', {}, end(2))]),
			]),
		).toEqual(['B1', 'C2', 'B3']);
		// A first row that starts one grid column in.
		expect(
			selected([
				row([cell('B1', {}, start), cell('C1'), cell('D1')], { gridBefore: 1 }),
				row([cell('A2'), cell('B2'), cell('C2'), cell('D2', {}, end(2))]),
			]),
		).toEqual(['C1', 'C2']);
		// A cell merged down leaves its column to no cell of the second row.
		expect(
			selected([
				row([cell('A1', { rowspan: 2 }, start), cell('B1'), cell('C1')]),
				row([cell('B2'), cell('C2', {}, end(2))]),
			]),
		).toEqual(['B1', 'B2']);
		// An end at the start of a row leaves that row out.
		expect(
			selected([
				row([cell('A1', {}, start), cell('B1')]),
				row([cell('A2'), cell('B2')]),
				row([cell('A3', {}, end(0)), cell('B3')]),
			]),
		).toEqual(['B1', 'B2']);
	});

	it('lists tables and pictures', () => {
		const view = editor();
		expect(goToTargets(view.state.doc, model, 'table').map((t) => t.label)).toEqual([
			'1: Cell text',
		]);
		expect(goToTargets(view.state.doc, model, 'graphic').map((t) => t.label)).toEqual([
			'1: A chart',
			'2',
		]);
	});
});

describe('goToTarget', () => {
	it('places the caret in a heading, a table cell and on a picture', () => {
		const view = editor();
		const [intro] = goToTargets(view.state.doc, model, 'heading');
		expect(goToTarget(view, intro!)).toBe(true);
		expect(view.state.selection.$from.parent.textContent).toBe('Introduction');
		goToTarget(view, goToTargets(view.state.doc, model, 'table')[0]!);
		expect(view.state.selection.$from.parent.textContent).toBe('Cell text');
		goToTarget(view, goToTargets(view.state.doc, model, 'graphic')[1]!);
		expect(view.state.selection).toBeInstanceOf(NodeSelection);
	});

	it('refuses a stale position', () => {
		const view = editor();
		expect(goToTarget(view, { label: 'gone', pos: 9999 })).toBe(false);
		expect(goToTarget(view, { label: 'not a picture', pos: 1, node: true })).toBe(false);
	});
});

describe('selectNextObject', () => {
	it('walks the pictures and wraps around', () => {
		const view = editor();
		view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, 1)));
		expect(selectNextObject(view)).toBe(true);
		const first = view.state.selection.from;
		selectNextObject(view);
		const second = view.state.selection.from;
		expect(second).toBeGreaterThan(first);
		selectNextObject(view);
		expect(view.state.selection.from).toBe(first);
	});

	it('does nothing without pictures', () => {
		const doc = schema.node('doc', null, [
			schema.nodes.paragraph!.create({ id: 'p' }, schema.text('x')),
		]);
		const view = new EditorView(document.createElement('div'), {
			state: EditorState.create({ doc, schema }),
		});
		expect(selectNextObject(view)).toBe(false);
	});
});

describe('Go To panel and Editing controls', () => {
	it('lists targets for the chosen kind and jumps to one', () => {
		const view = editor();
		const anchor = document.createElement('button');
		document.body.append(anchor);
		let closed = 0;
		openGoToPanel(anchor, view, model, () => closed++);
		const panel = document.querySelector('.go-to-panel')!;
		const items = () => [...panel.querySelectorAll<HTMLButtonElement>('[role="option"]')];
		expect(items().map((b) => b.textContent)).toEqual(['Introduction', '  Details']);
		const kind = panel.querySelector<HTMLSelectElement>('select')!;
		kind.value = 'table';
		kind.dispatchEvent(new Event('change'));
		expect(items()).toHaveLength(1);
		items()[0]!.click();
		expect(view.state.selection.$from.parent.textContent).toBe('Cell text');
		expect(closed).toBe(1);
		kind.value = 'bookmark';
		kind.dispatchEvent(new Event('change'));
		kind.value = 'heading';
		kind.dispatchEvent(new Event('change'));
		expect(items()).toHaveLength(2);
	});

	it('says when there is nothing to go to', () => {
		const doc = schema.node('doc', null, [schema.nodes.paragraph!.create({ id: 'p' })]);
		const view = new EditorView(document.createElement('div'), {
			state: EditorState.create({ doc, schema }),
		});
		const anchor = document.createElement('button');
		document.body.append(anchor);
		openGoToPanel(anchor, view, model, () => {});
		expect(document.querySelector('.go-to-list')!.textContent).toBe('Nothing to go to.');
	});

	it('offers Find, Replace and Select with caret menus that emit their actions', () => {
		const ribbon = createRibbon();
		const seen: unknown[] = [];
		ribbon.addEventListener('ribbon-action', (event) => seen.push((event as CustomEvent).detail));
		const find = ribbon.querySelector<HTMLSelectElement>('select[aria-label="Find options"]')!;
		find.value = 'goto';
		find.dispatchEvent(new Event('change'));
		const select = ribbon.querySelector<HTMLSelectElement>('select[aria-label="Select options"]')!;
		select.value = 'objects';
		select.dispatchEvent(new Event('change'));
		expect(seen).toEqual([{ type: 'goTo' }, { type: 'selectObjects' }]);
		expect(find.selectedIndex).toBe(-1);
		expect(
			ribbon.querySelectorAll('[data-panel="Home"] [data-label="Editing"] .ribbon-split-inline'),
		).toHaveLength(2);
	});
});
