// @vitest-environment jsdom
// Column and row borders dragged in an open header or footnote, saved in its own part.
import { loadWordTableTools } from 'ooxml-core/docx/ui';
import { expect, it, vi } from 'vitest';
import { setUpEditors } from './__fixtures__/picture-stories';
import { firstTable, FOUR, openBody, p } from './__fixtures__/table-stories';
import { applyColumnMove, applyRowHeight, tableResizeReason } from './table-resize-edit';
import { borderAt } from './table-resize-hit';

setUpEditors();

it.each([
	['header', 'word/header1.xml'],
	['footnote', 'word/footnotes.xml'],
] as const)('resizes a table in a %s', async (story, part) => {
	const { core, view, xml } = await openBody(FOUR + p('end'), false, story);
	expect(view).not.toBe(core.view);
	const tools = await loadWordTableTools();
	const table = () => firstTable(view.state.doc);
	expect(tableResizeReason(core, table().table)).toBeUndefined();
	applyColumnMove(core, tools, table(), { edge: 1, deltaTwips: 500, mode: 'neighbour' });
	applyRowHeight(core, tools, table(), 1, 700);
	const saved = await xml(part);
	expect([...saved.matchAll(/<w:gridCol w:w="(\d+)"/g)].map((m) => m[1])).toEqual(['2500', '1500']);
	expect(saved).toMatch(/<w:trHeight [^>]*w:val="700"/);
	expect(await xml()).not.toContain('w:gridCol');
});

it('leaves it alone where stories are locked or others edit too', async () => {
	const { core, view } = await openBody(FOUR + p('end'), false, 'header');
	const { table } = firstTable(view.state.doc);
	vi.spyOn(core.collab, 'active', 'get').mockReturnValue(true);
	expect(tableResizeReason(core, table)).toBe('tableTab.editable');
	vi.spyOn(core.host, 'canEditOutsideBody').mockReturnValue(false);
	expect(tableResizeReason(core, table)).toBe('tableTab.resizeLocked');
	vi.restoreAllMocks();
});

it('finds only the borders of the open story', async () => {
	const { core, view } = await openBody(FOUR + p('end'), false, 'header');
	const canvas = core.shell.canvas!;
	const root = canvas.getRootNode() as unknown as { elementFromPoint?: unknown };
	const own = view.dom.querySelector('td')!;
	const drawn = document.createElement('div');
	drawn.className = 'dve-print-cell';
	canvas.append(drawn);
	root.elementFromPoint = () => own;
	expect(borderAt(view, canvas, 0, 0)?.hit.element).toBe(own);
	root.elementFromPoint = () => drawn;
	expect(borderAt(view, canvas, 0, 0)).toBeUndefined();
	delete root.elementFromPoint;
});
