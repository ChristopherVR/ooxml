// The whole-model `DocumentAdapter<Workbook>` for `bindDocument`: `write` reconciles the full
// workbook into the shared maps (only differences are written), `read` materialises a workbook.
// Products with an edit session should prefer `bindWorkbookSession`, which writes per edit.
import type * as Y from 'yjs';
import type { DocumentAdapter } from '../../collab/binding';
import { LEFT_OUT_MESSAGE } from '../../collab/refusal';
import type { Workbook, Worksheet } from '../model';
import { copyProjectBindings, copyProjectSource } from '../vba-source-state';
import { defaultViewWorkbook } from '../named-view-default';
import { DeferredPartMap } from '../read/deferred-parts';
import { markShared, MISSING_SHEET, requireSharedSheet } from '../shared-view';
import { createWorkbook } from '../workbook';
import { applyShared } from './apply';
import { emptyDirty } from './dirty';
import { sharedTypes, sharedWorkbook } from './schema';
import { missingVisibleSheet, SheetKeys } from './sheets';
import { defaultStyleOf, isCellStyle } from './styles';
import { shareAll, writeWorkbook } from './write';

export interface XlsxAdapterOptions {
	/**
	 * The workbook `read` starts from (cloned), so what the shared schema does not carry (charts,
	 * comments, conditional formats, ...) survives; default a new empty workbook.
	 */
	base?: () => Workbook;
}

/** Whether the shared document holds no workbook yet. */
export function isSharedWorkbookEmpty(doc: Y.Doc): boolean {
	const { sheets, meta } = sharedWorkbook(doc);
	return !sheets.size && !meta.has('v');
}

const holdsFormula = (sheet: Worksheet): boolean =>
	[...sheet.rows.values()].some((row) =>
		[...row.values()].some((cell) => cell.formula !== undefined),
	);

function copyBase(base: Workbook): Workbook {
	const { source, ...model } = defaultViewWorkbook(base);
	const copy: Workbook = structuredClone(model);
	if (source) {
		const { parts, ...metadata } = source;
		copy.source = {
			...structuredClone(metadata),
			parts: parts instanceof DeferredPartMap ? parts.copy() : structuredClone(parts),
		};
	}
	copyProjectBindings(base, copy);
	copyProjectSource(base, copy);
	return copy;
}

/**
 * Materialises the shared workbook (onto a clone of `base` when given). A value a peer wrote that
 * fails its field's check is left out, and the workbook's `warnings` say so.
 * Throws while a previously populated room awaits its last visible sheet.
 */
export function readSharedWorkbook(doc: Y.Doc, base?: Workbook): Workbook {
	const shared = sharedWorkbook(doc);
	if (missingVisibleSheet(shared)) throw new Error(MISSING_SHEET);
	const workbook = base ? copyBase(base) : createWorkbook();
	if (!base) {
		const style = shared.styles.get(defaultStyleOf(shared.meta));
		if (isCellStyle(style)) workbook.styles = [structuredClone(style)];
	}
	let leftOut = false;
	markShared(workbook);
	applyShared(shared, new SheetKeys(doc.clientID), workbook, emptyDirty(true), undefined, () => {
		leftOut = true;
	});
	// Peers calculate for themselves, so the room can hold a formula without its result, or with one
	// from before the last edit of a cell it reads: whoever opens a save of this calculates it.
	if (workbook.sheets.some(holdsFormula)) workbook.valuesStale = true;
	if (leftOut && !workbook.warnings.includes(LEFT_OUT_MESSAGE))
		workbook.warnings.push(LEFT_OUT_MESSAGE);
	return workbook;
}

/** Writes differences only. Throws while a sheet conflict is unresolved. */
export function writeSharedWorkbook(doc: Y.Doc, workbook: Workbook, origin?: unknown): void {
	requireSharedSheet(workbook);
	const sharedView = defaultViewWorkbook(workbook);
	const shared = sharedWorkbook(doc);
	if (missingVisibleSheet(shared)) throw new Error(MISSING_SHEET);
	doc.transact(() => {
		shareAll(shared);
		writeWorkbook(
			shared,
			new SheetKeys(doc.clientID),
			sharedView,
			{ kind: 'all' },
			sharedView === workbook,
		);
	}, origin);
}

export function xlsxDocumentAdapter(options: XlsxAdapterOptions = {}): DocumentAdapter<Workbook> {
	return {
		isEmpty: isSharedWorkbookEmpty,
		read: (doc) => readSharedWorkbook(doc, options.base?.()),
		write: (doc, model, origin) => writeSharedWorkbook(doc, model, origin),
		observe: (doc, onChange) => {
			const shared = sharedWorkbook(doc);
			const types = sharedTypes(shared);
			let origin: unknown;
			let changed = false;
			const mark = (_events: unknown, transaction: Y.Transaction): void => {
				changed = true;
				origin = transaction.origin;
			};
			const flush = (): void => {
				if (!changed) return;
				changed = false;
				if (!missingVisibleSheet(shared)) onChange(origin);
			};
			for (const type of types) type.observeDeep(mark);
			doc.on('afterTransaction', flush);
			return () => {
				for (const type of types) type.unobserveDeep(mark);
				doc.off('afterTransaction', flush);
			};
		},
	};
}
