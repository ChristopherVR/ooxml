// Shows a version of the open workbook that others stored. Where it can, as a change of the open
// workbook: only what differs is written, and the selection, the cells on screen and the undo steps
// go with their cells. Otherwise as a new workbook in its place, with a new undo history.
import {
	loadWorkbookAdopter,
	type SheetShifts,
	type WorkbookAdopter,
} from 'ooxml-core/xlsx/collab';
import type { DrawingObject, Worksheet } from 'ooxml-core/xlsx';
import type { DocumentStoredVersion } from 'ooxml-core/embedding';
import type { Selection } from 'ooxml-core/xlsx/ui';
import { assertReplaceable } from '../files/content-replacement';
import { csvImportOptions } from './csv-preferences';
import type { EditorCore } from './editor-core';
import { isSaving, loadInto, openWorkbook, showReplacement } from './editor-files';
import type { GridControllerExt } from './grid';
import { prepareChartPainter } from './grid/chart-painter';

export interface ShowOptions {
	/** The version holds edits that are not stored. */
	hasUnsaved: boolean;
	/** It was put together here, so its formulas still have to be calculated. */
	isCombined: boolean;
	/** A save shows what it stored; at any other time a save under way comes first. */
	isSaved?: boolean;
	/** The workbook is another file now, or is not followed any more. */
	isStopped(): boolean;
}

/** The drawing the user selected, in the list as others left it. */
function drawingAt(
	drawings: readonly DrawingObject[],
	index: number,
	selected: DrawingObject | undefined,
): number | undefined {
	if (!selected) return undefined;
	const name = (drawing: DrawingObject | undefined) =>
		drawing && 'name' in drawing ? drawing.name : undefined;
	const isSame = (drawing: DrawingObject | undefined) =>
		drawing === selected ||
		(!!drawing && drawing.kind === selected.kind && name(drawing) === name(selected));
	if (isSame(drawings[index])) return index;
	const found = drawings.flatMap((drawing, at) => (isSame(drawing) ? [at] : []));
	return found.length === 1 ? found[0] : undefined;
}

/** Keeps the first cell on screen where it is while rows and columns before it move. */
function holdScreen(core: EditorCore, movePlace: WorkbookAdopter['movePlace']) {
	const grid = core.ctx.grid() as Partial<GridControllerExt> | undefined;
	const view = grid?.view;
	const sheet = view?.sheet();
	if (!view || !sheet) return undefined;
	const { metrics, geometry } = view;
	const first = { row: metrics.rowAt(geometry.mainOy), col: metrics.colAt(geometry.mainOx) };
	const into = {
		x: geometry.mainOx - metrics.colLeft(first.col),
		y: geometry.mainOy - metrics.rowTop(first.row),
	};
	const { rows, cols } = view.visible;
	return (shifts: SheetShifts) => {
		// What is about to be pasted no longer is where it was copied.
		if (shifts.size) grid.clipboard?.clearMarquee();
		if (view.sheet() !== sheet) return;
		const place = movePlace(first, shifts.get(sheet) ?? []);
		view.ensureExtent(place.row + rows.length, place.col + cols.length);
		const now = view.geometry;
		const x = view.metrics.colLeft(place.col) + into.x - now.mainOx;
		const y = view.metrics.rowTop(place.row) + into.y - now.mainOy;
		if (Math.abs(x) >= 1) view.scroller.scrollLeft += x;
		if (Math.abs(y) >= 1) view.scroller.scrollTop += y;
		if (Math.abs(x) >= 1 || Math.abs(y) >= 1) view.paint();
	};
}

/**
 * Rejects, with the workbook as it was, when it was edited or replaced while the version was read.
 * Resolves with false when the version says nothing new.
 */
export async function showVersion(
	core: EditorCore,
	{ bytes, fileName }: Pick<DocumentStoredVersion, 'bytes' | 'fileName'>,
	{ hasUnsaved, isCombined, isSaved = false, isStopped }: ShowOptions,
): Promise<boolean> {
	const { fileGeneration, workbook: before, session } = core;
	let { revision } = core;
	const check = () =>
		assertReplaceable({
			open: core.host.isConnected && !!before && core.workbook === before && !isStopped(),
			shared: core.collab.busy || !!core.collab.wanted,
			changed:
				core.revision !== revision ||
				core.fileGeneration !== fileGeneration ||
				(!isSaved && isSaving(core)) ||
				!!core.ctx.grid()?.isEditing(),
		});
	const isIdle = () => {
		check();
		assertReplaceable({ open: true, changed: core.loading || core.vba.hasProjectChanges });
	};
	isIdle();
	const [{ workbook: next }, adopter] = await Promise.all([
		openWorkbook(bytes, {
			// The open workbook has the results, and calculates only what depends on a change.
			deferCalculation: true,
			csv: csvImportOptions(),
			fileName,
			...(core.limits && { limits: { ...core.limits } }),
		}),
		loadWorkbookAdopter(),
	]);
	await prepareChartPainter(next);
	isIdle();

	const wasDirty = core.dirty.dirty;
	const { isFileReadOnly } = core;
	let isNew = true;
	let isInPlace = !!session && !next.hasBasicCatalog && adopter.canAdopt(before!, next);
	if (isInPlace) {
		const release = holdScreen(core, adopter.movePlace);
		const drawings = new Map<Worksheet, readonly DrawingObject[]>(
			before!.sheets.map((sheet) => [sheet, [...sheet.drawings]]),
		);
		let shifts: SheetShifts = new Map();
		const move = (selection: Selection, sheet: Worksheet): Selection => {
			const { drawing, drawings: _others, groupChild: _child, ...cells } = selection;
			const moved = adopter.moveSelection(cells, shifts.get(sheet) ?? []);
			const old = drawings.get(sheet) ?? [];
			if (drawing === undefined) return moved;
			if (sheet.drawings.length === old.length && sheet.drawings.every((d, i) => d === old[i]))
				return { ...selection, ...moved };
			const at = drawingAt(sheet.drawings, drawing, old[drawing]);
			return at === undefined ? moved : { ...moved, drawing: at };
		};
		try {
			core.takeVersion(hasUnsaved, () => {
				isNew = adopter.adoptWorkbook(session!, next, {
					label: 'Remote change',
					isCombined,
					moved: (found) => {
						shifts = found;
						core.followCells(before!.sheets, move);
					},
				});
			});
			release?.(shifts);
		} catch (error) {
			// The workbook may be half of each version now, which must be neither edited nor saved:
			// open the whole of the new one.
			console.error(error);
			isInPlace = false;
			isNew = true;
			core.setFileReadOnly(true);
			({ revision } = core);
		}
	}
	if (!isInPlace) {
		await loadInto(
			core,
			bytes,
			undefined,
			undefined,
			undefined,
			undefined,
			(workbook, calculate) => {
				check();
				let isCalculationStopped = false;
				core.takeVersion(hasUnsaved, () => {
					isCalculationStopped = showReplacement(core, before!, workbook, calculate);
				});
				return isCalculationStopped;
			},
		);
		// Another load took over while this one was read.
		assertReplaceable({ open: core.workbook !== before && core.fileGeneration === fileGeneration });
		core.setFileReadOnly(isFileReadOnly);
	}
	// Somebody renamed the file. The name a host gave a document of its own storage stays.
	if (core.fileStorage) core.fileName = fileName;
	// Only then: an offer to restore unsaved changes of an earlier visit stays.
	if (wasDirty && !hasUnsaved) core.recovery?.saved();
	core.requestRender();
	return isNew;
}
