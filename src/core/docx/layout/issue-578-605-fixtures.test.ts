import { readFile } from 'node:fs/promises';
import { describe, expect, it } from 'vitest';
import { computeListLabels, loadDocx, resolveParagraphFormatting } from '../index';
import { shapeAppearance } from '../shape-svg';
import { adaptDocumentModel, createFakeMeasurer, layoutDocumentModel } from './index';
import type { LayoutParagraph, LayoutTable } from './input';
import { flowStory } from './story-flow';

const measurer = createFakeMeasurer();

async function load(name: string) {
	return (
		await loadDocx(
			await readFile(new URL(`./fixtures/word-layout-reports/${name}`, import.meta.url)),
		)
	).model;
}

function pageTexts(model: Awaited<ReturnType<typeof load>>) {
	const result = layoutDocumentModel(model, measurer);
	return result.pages.map((page) =>
		page.columns.flatMap((col) =>
			col.blocks.flatMap((block) =>
				block.kind === 'paragraph'
					? [block.lines.map((l) => l.fragments.map((f) => f.text ?? '').join('')).join('')]
					: [`[TABLE:${block.rows.length}]`],
			),
		),
	);
}

describe('real Word 16 reproducer fixtures (#578-#605)', () => {
	it('#578: keepNext chains longer than a page match Word page breaks', async () => {
		const pages = pageTexts(await load('issue-578-keepnext-chain-longer-than-page.docx'));
		expect(pages).toHaveLength(4);
		expect(pages[0]).toHaveLength(48);
		expect(pages[1]).toHaveLength(50);
		expect(pages[1]?.[0]).toMatch(/^P49 /);
		expect(pages[2]).toHaveLength(50);
		expect(pages[2]?.[0]).toMatch(/^P99 /);
		expect(pages[3]?.[0]).toMatch(/^P149 /);

		const afterBreak = pageTexts(await load('issue-578-keepnext-chain-after-page-break.docx'));
		expect(afterBreak).toHaveLength(4);
		expect(afterBreak[1]).toHaveLength(50);
		expect(afterBreak[1]?.[0]).toMatch(/^P11 /);
	});

	it('#579: multi-line keepNext paragraph without keepLines splits across page 1 and page 2', async () => {
		const pages = pageTexts(await load('issue-579-keepnext-multiline-paragraph-split.docx'));
		expect(pages[1]?.[0]).not.toMatch(/^P\d+ /);
	});

	it('#580: keepNext paragraph starting with a page break inserts no blank page', async () => {
		const pages = pageTexts(await load('issue-580-keepnext-page-break-paragraph.docx'));
		expect(pages).toHaveLength(3);
		expect(pages[1]?.[0]).toMatch(/^P11 /);
	});

	it('#581: direct and derived w:firstLine cancel inherited style w:hanging', async () => {
		const m = await load('issue-581-firstline-over-style-hanging.docx');
		const resolved = m.blocks
			.filter((b) => b.type === 'paragraph')
			.slice(0, 5)
			.map((p) => resolveParagraphFormatting(p, m.paragraphStyles));
		expect(resolved[0]?.hangingTwips).toBe(284);
		for (const item of resolved.slice(1)) expect(item.hangingTwips).toBeUndefined();
		expect(resolved[3]?.firstLineTwips).toBe(360);
	});

	it('#582: direct bottom w:pBdr merges side by side with boxed style', async () => {
		const m = await load('issue-582-direct-bottom-border-on-boxed-style.docx');
		const p = m.blocks.find((b) => b.type === 'paragraph' && b.borders?.bottom);
		expect(p?.type).toBe('paragraph');
		if (p?.type === 'paragraph') {
			const r = resolveParagraphFormatting(p, m.paragraphStyles);
			expect(Object.keys(r.borders ?? {}).sort()).toEqual(['bottom', 'left', 'right', 'top']);
			expect(r.borders?.bottom?.sizeEighthPoints).toBe(18);
		}
	});

	it('#583 & #584: unbroken side borders in groups, separate boxes when indents differ', async () => {
		const m583 = await load('issue-583-border-group-with-spacing.docx');
		const res583 = layoutDocumentModel(m583, measurer);
		const boxes583 = res583.pages[0]!.columns[0]!.blocks.filter((b) => b.kind === 'paragraph');
		const b0 = boxes583[0]!;
		const b1 = boxes583[1]!;
		const b0Bottom = b0.yPx + (b0.frame?.topPx ?? 0) + (b0.frame?.heightPx ?? b0.heightPx);
		expect(b0Bottom).toBeCloseTo(b1.yPx + (b1.frame?.topPx ?? 0), 3);

		const m584 = await load('issue-584-boxes-different-indents.docx');
		const adapted584 = adaptDocumentModel(m584);
		const p0 = adapted584.sections[0]!.blocks[0] as LayoutParagraph;
		const p1 = adapted584.sections[0]!.blocks[1] as LayoutParagraph;
		expect(p0.borders?.bottom).toBeDefined();
		expect(p1.borders?.top).toBeDefined();
	});

	it('#585: resolves wps:style fillRef variants against the document theme', async () => {
		const m = await load('issue-585-shape-fillref-variants.docx');
		const fills = m.blocks.flatMap((b) =>
			b.type === 'paragraph'
				? b.runs.flatMap((r) =>
						r.image?.shape ? [shapeAppearance(r.image.shape, m.theme).fill] : [],
					)
				: [],
		);
		expect(fills.map((f) => f.toUpperCase())).toEqual([
			'#FFFFFF',
			'#E97132',
			'#FF0000',
			'#FFFFFF',
			'NONE',
		]);
	});

	it('#587: shifts left-aligned tables left by first cell left margin in mode 11', async () => {
		const m11 = await load('issue-587-table-indent-mode11.docx');
		const m15 = await load('issue-587-table-indent-mode15-control.docx');
		const indents = (m: typeof m11) =>
			adaptDocumentModel(m)
				.sections[0]!.blocks.filter((b): b is LayoutTable => b.kind === 'table')
				.slice(0, 3)
				.map((t) => Number((t.indentPx ?? 0).toFixed(2)));
		expect(indents(m11)).toEqual([-7.2, 40.8, 48]);
		expect(indents(m15)).toEqual([0, 48, 48]);
	});

	it('#588: joins hidden paragraph marks and drops empty hidden-mark paragraphs', async () => {
		const m = await load('issue-588-hidden-paragraph-mark.docx');
		const adapted = adaptDocumentModel(m);
		expect(adapted.sections[0]!.blocks.length).toBeLessThan(m.blocks.length);
	});

	it('#589: expands header and footer height for wrapTopAndBottom floating pictures', async () => {
		const m = await load('issue-589-footer-picture-top-and-bottom.docx');
		const footer = m.sections?.[0]?.footers?.default;
		expect(footer).toBeDefined();
		const flow = flowStory(m, footer!.blocks, 456, measurer, {}, () => {});
		expect(flow.heightPx).toBeGreaterThan(60);
	});

	it('#590: shares counters per abstractNum across multiple w:num instances', async () => {
		const m = await load('issue-590-list-counter-shared-by-abstractnum.docx');
		const labels = [...computeListLabels(m).values()].map((l) => l.text);
		expect(labels.slice(0, 12)).toEqual([
			'I.',
			'II.',
			'III.',
			'I.',
			'II.',
			'III.',
			'1.',
			'2.',
			'3.',
			'1.',
			'2.',
			'3.',
		]);
	});

	it('#591: widens auto-fit columns to longest unbreakable words', async () => {
		const m = await load('issue-591-autofit-long-words.docx');
		const res = layoutDocumentModel(m, measurer);
		const tables = res.pages.flatMap((p) =>
			p.columns.flatMap((c) => c.blocks.filter((b) => b.kind === 'table')),
		);
		expect(tables).toHaveLength(2);
		for (const table of tables) expect(table.rows[0]!.cells[0]![0]!.lines).toHaveLength(1);
	});

	it('#593 & #595: pins negative-offset floating table and moves normal table clear of floating table', async () => {
		const res593 = layoutDocumentModel(
			await load('issue-593-floating-table-negative-offset.docx'),
			measurer,
		);
		const b593 = res593.pages[0]!.columns[0]!.blocks;
		const ft593 = b593.find((b) => b.kind === 'table')!;
		const p4 = b593[b593.indexOf(ft593) + 1]!;
		expect(p4.yPx).toBeGreaterThanOrEqual(ft593.yPx + ft593.heightPx);

		const res595 = layoutDocumentModel(
			await load('issue-595-table-right-after-floating-table.docx'),
			measurer,
		);
		const tbls595 = res595.pages[0]!.columns[0]!.blocks.filter((b) => b.kind === 'table');
		expect(tbls595[1]!.yPx).toBeGreaterThanOrEqual(tbls595[0]!.yPx + tbls595[0]!.heightPx - 0.5);
	});

	it('#600: table row keepNext matches Word across all three reproducer files', async () => {
		const allRows = pageTexts(await load('issue-600-table-rows-keepnext.docx'));
		expect(allRows[0]).toHaveLength(42);
		expect(allRows[1]?.[0]).toBe('[TABLE:6]');

		const lastRow = pageTexts(await load('issue-600-table-last-row-keepnext.docx'));
		expect(lastRow[0]?.at(-1)).toBe('[TABLE:5]');
		expect(lastRow[1]?.[0]).toBe('[TABLE:1]');

		const across = pageTexts(await load('issue-600-table-rows-keepnext-across-page.docx'));
		expect(across[0]).toHaveLength(46);
		expect(across[1]?.[0]).toBe('[TABLE:6]');
	});

	it('#601: drops Hyperlink character style on TOC w:hyperlink entries', async () => {
		const m = await load('issue-601-toc-entry-hyperlink-style.docx');
		const adapted = adaptDocumentModel(m);
		const runs = adapted.sections[0]!.blocks.flatMap((b) =>
			b.kind === 'paragraph' ? b.runs.filter((r) => r.text.includes('Lorem ipsum')) : [],
		);
		expect(runs.length).toBeGreaterThan(0);
		for (const run of runs) {
			expect(run.color).toBeUndefined();
			expect(run.underline).toBeFalsy();
		}
	});

	it('#602, #603, #604, #605: tab line height, empty numbered height, cell spacing collapse, right-tab trailing space', async () => {
		// #602: 24 pt tab run produces same line height as 10 pt control
		const r602 = layoutDocumentModel(await load('issue-602-tab-run-larger-font.docx'), measurer);
		const c602 = layoutDocumentModel(
			await load('issue-602-tab-run-same-font-control.docx'),
			measurer,
		);
		const hOf = (res: typeof r602) => {
			const b = res.pages[0]!.columns[0]!.blocks[0]!;
			return b.kind === 'paragraph' ? b.heightPx : 0;
		};
		expect(hOf(r602)).toBeCloseTo(hOf(c602), 3);

		// #604: collapsed cell spacing is shorter than added-spacing control
		const r604 = layoutDocumentModel(await load('issue-604-cell-spacing-collapse.docx'), measurer);
		const c604 = layoutDocumentModel(
			await load('issue-604-cell-spacing-added-control.docx'),
			measurer,
		);
		const tblH = (res: typeof r604) =>
			res.pages[0]!.columns[0]!.blocks.find((b) => b.kind === 'table')!.heightPx;
		expect(tblH(r604)).toBeLessThan(tblH(c604) - 5);

		// #605: trailing space hangs past right tab stop (matches control without trailing space)
		const r605 = layoutDocumentModel(
			await load('issue-605-right-aligned-trailing-space.docx'),
			measurer,
		);
		const c605 = layoutDocumentModel(
			await load('issue-605-right-aligned-trailing-space-control.docx'),
			measurer,
		);
		const lineBX = (res: typeof r605) => {
			const p = res.pages[0]!.columns[0]!.blocks.find(
				(b) =>
					b.kind === 'paragraph' &&
					b.lines.some((l) => l.fragments.some((f) => f.text.includes('Line B'))),
			);
			return p?.kind === 'paragraph' ? (p.lines[0]!.fragments[0]?.xPx ?? 0) : -1;
		};
		expect(lineBX(r605)).toBeCloseTo(lineBX(c605), 3);
	});

	it('#592: widens auto-fit w:noWrap cells to stay on one line unlike control', async () => {
		const rBug = layoutDocumentModel(await load('issue-592-nowrap-auto-width.docx'), measurer);
		const rCtrl = layoutDocumentModel(
			await load('issue-592-wrap-auto-width-control.docx'),
			measurer,
		);
		const tBug = rBug.pages[0]!.columns[0]!.blocks.find((b) => b.kind === 'table')!;
		const tCtrl = rCtrl.pages[0]!.columns[0]!.blocks.find((b) => b.kind === 'table')!;
		expect(tBug.rows[0]!.cells[0]![0]!.lines).toHaveLength(1);
		expect(tCtrl.rows[0]!.cells[0]![0]!.lines.length).toBeGreaterThan(1);
		expect(tBug.widthPx!).toBeGreaterThan(tCtrl.widthPx!);
	});

	it('#596: moves negative-tblpY floating tables to the next page when they do not fit', async () => {
		const r1 = layoutDocumentModel(
			await load('issue-596-floating-table-negative-offset-at-page-bottom.docx'),
			measurer,
		);
		expect(
			r1.pages.map((p) => p.columns[0]!.blocks.filter((b) => b.kind === 'table').length),
		).toEqual([0, 1]);
		const r2 = layoutDocumentModel(
			await load('issue-596-floating-table-negative-offset-taller-than-space-left.docx'),
			measurer,
		);
		expect(
			r2.pages.map((p) => p.columns[0]!.blocks.filter((b) => b.kind === 'table').length),
		).toEqual([0, 1, 1]);
	});

	it('#597, #598, #599: resolves cell border conflicts, band1Horz tcBorders, and header-adjusted banding', async () => {
		const t597 = adaptDocumentModel(
			await load('issue-597-cell-border-conflict.docx'),
		).sections[0]!.blocks.filter((b): b is LayoutTable => b.kind === 'table');
		expect(t597[0]!.rows[1]!.cells[0]!.borders?.top?.widthPx).toBeGreaterThan(0);
		expect(t597[1]!.rows[1]!.cells[0]!.borders?.top?.widthPx).toBeCloseTo(2, 2);
		expect(t597[2]!.rows[0]!.cells[1]!.borders?.left?.widthPx).toBeGreaterThan(0);

		const t598 = adaptDocumentModel(
			await load('issue-598-band-borders.docx'),
		).sections[0]!.blocks.find((b): b is LayoutTable => b.kind === 'table')!;
		for (const row of t598.rows) {
			expect(row.cells[0]!.borders?.top).toBeDefined();
			expect(row.cells[0]!.borders?.bottom).toBeDefined();
		}

		const t599 = adaptDocumentModel(
			await load('issue-599-banding-with-header-row.docx'),
		).sections[0]!.blocks.find((b): b is LayoutTable => b.kind === 'table')!;
		expect(t599.rows.map((r) => r.cells[0]!.shading ?? null)).toEqual([
			'#5D394B',
			'#EDEDED',
			null,
			'#EDEDED',
			null,
			'#EDEDED',
		]);
	});

	it('#606 & #607: advances defaultTabStop 709 past stop 11 and preserves multiple w:sym fonts in one run', async () => {
		const r606 = layoutDocumentModel(await load('issue-606-default-tab-stop-709.docx'), measurer);
		const xs = r606.pages[0]!.columns[0]!.blocks.filter((b) => b.kind === 'paragraph')
			.map((b) => b.lines[0]?.fragments.find((f) => f.text.includes('X'))?.xPx)
			.filter((x): x is number => x !== undefined);
		// Stops 10, 11, 12, 13 must strictly increase (not stall at stop 11).
		expect(xs.some((x) => x > 560)).toBe(true);
		expect(xs.some((x) => x > 610)).toBe(true);

		const adapted607 = adaptDocumentModel(await load('issue-607-sym-several-in-one-run.docx'));
		const first = adapted607.sections[0]!.blocks[0] as LayoutParagraph;
		const symFonts = first.runs
			.filter((r) => (r.text.codePointAt(0) ?? 0) >= 0xf000)
			.map((r) => r.fontFamily);
		expect(symFonts).toEqual(['Wingdings', 'Wingdings', 'Wingdings', 'Symbol']);
	});
});
