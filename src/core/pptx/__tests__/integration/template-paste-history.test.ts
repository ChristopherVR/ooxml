import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { findSharedOwnedParts } from '../../../opc/part-ownership';
import { resolvePartPath } from '../../../opc/relationships';
import { EditorHistory } from '../../editor/render/editor-history';
import {
	buildSaveSlides,
	partitionTemplateElements,
	restoreTemplateHistory,
	type TemplateElementPartition,
} from '../../editor/render/template-editing';
import {
	open,
	pasteInherited,
	relationshipsOf,
	withLayoutArtwork,
} from './template-paste-fixtures';

it.each([
	{ artwork: false, reread: false },
	{ artwork: true, reread: false },
	{ artwork: true, reread: true },
	{ artwork: false, reread: true },
])(
	'undo and redo a saved layout chart (artwork $artwork, reread $reread)',
	async ({ artwork, reread }) => {
		const { handler, slide, data, layout } = await open(
			artwork ? await withLayoutArtwork() : undefined,
		);
		const history = new EditorHistory<TemplateElementPartition>();
		history.record(structuredClone(partitionTemplateElements(data.slides)), 'Paste');
		const chart = slide.elements.find(({ type }) => type === 'chart')!;
		const copy = pasteInherited(slide, chart, 'layout-pasted');
		let state = partitionTemplateElements(data.slides);
		const save = async (expected: number) => {
			const bytes = await handler.save(
				buildSaveSlides(state.slides, state.templateElementsBySlideId),
			);
			const zip = await JSZip.loadAsync(bytes);
			const xml = await zip.file(layout)!.async('string');
			expect(xml.match(/<p:graphicFrame>/gu) ?? []).toHaveLength(expected);
			expect(xml.includes('name="Logo"')).toBe(artwork);
			if (artwork && expected) {
				expect(xml.indexOf('name="Logo"')).toBeLessThan(xml.indexOf('<p:graphicFrame>'));
			}
			const ids = [...xml.matchAll(/<p:cNvPr[^>]*\bid="(\d+)"/gu)].map((match) => match[1]);
			expect(new Set(ids).size).toBe(ids.length);
			expect(await findSharedOwnedParts(zip)).toEqual([]);
			const relationships = await relationshipsOf(zip, layout);
			for (const [, id] of xml.matchAll(/<c:chart\b[^>]*r:id="([^"]+)"/gu)) {
				const target = relationships.get(id!)!.target;
				expect(zip.file(resolvePartPath(layout, target))).toBeTruthy();
			}
			const reopened = await open(new Uint8Array(bytes));
			const inherited = reopened.slide.elements.filter(
				({ id, type }) => id.startsWith('layout-') && type === 'chart',
			);
			expect(inherited).toHaveLength(expected);
			expect(
				reopened.slide.elements.filter(
					({ id, type }) => !id.startsWith('layout-') && type === 'chart',
				),
			).toHaveLength(1);
			reopened.handler.dispose();
		};
		await save(1);
		if (reread) {
			await handler.getLayoutPreview(layout);
			const fresh = await handler.getTemplateElementsForSlide(slide.id);
			expect(fresh.filter(({ type }) => type === 'chart').map(({ id }) => id)).toEqual([copy.id]);
			state.templateElementsBySlideId[slide.id] = structuredClone(fresh);
		}
		state = restoreTemplateHistory(state, history.undo(structuredClone(state))!.snapshot);
		await save(0);
		if (reread)
			expect(
				(await handler.getLayoutPreview(layout))?.elements.some(({ type }) => type === 'chart'),
			).toBe(false);
		await save(0);
		state = restoreTemplateHistory(state, history.redo(structuredClone(state))!.snapshot);
		expect(state.templateElementsBySlideId[slide.id]!.some(({ id }) => id === copy.id)).toBe(true);
		await save(1);
		await save(1);
		handler.dispose();
	},
);
