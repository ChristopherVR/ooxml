// Workbook settings in a shared workbook: the top-level `xlsx:book` map, last writer wins per key:
//   props  document properties (core, extended and custom); a custom property of a variant type
//          the model keeps as XML (`raw`) stays with the peer that read it
//   lock   workbook structure protection `{ on, h?, m? }` (legacy and modern password hashes)
//   refMode  formula and grid reference style
// Read only from a room stamped `meta.settings = 1`, like the sheet settings (settings.ts).
import type * as Y from 'yjs';
import type { CustomProperty, ModernPasswordHash, Workbook, WorkbookProperties } from '../model';
import { isJson } from '../share/checks';
import { isRecord, jsonEqual, setIfChanged } from './schema';
import { checkEach, type Checks, clone, every, isBool, isText, pass } from './setting-checks';
import { isModernHash } from './settings';

const isCount = (v: unknown): boolean =>
	typeof v === 'number' && Number.isFinite(v) && Math.abs(v) <= 2 ** 53;

const isCustom = (raw: unknown): raw is CustomProperty => {
	if (!isRecord(raw) || !isText(raw.name, 255)) return false;
	if (raw.pid !== undefined && !(Number.isInteger(raw.pid) && isCount(raw.pid))) return false;
	if (raw.linkTarget !== undefined && !isText(raw.linkTarget, 255)) return false;
	const { type, value } = raw;
	if (type === 'lpwstr' || type === 'filetime') return isText(value);
	if (type === 'i4' || type === 'r8') return isCount(value);
	return type === 'bool' && isBool(value);
};

const PROPERTIES: Checks = {
	...checkEach(
		isText,
		'title subject creator keywords description lastModifiedBy created modified category ' +
			'contentStatus revision language identifier lastPrinted version application appVersion ' +
			'company manager hyperlinkBase template presentationFormat',
	),
	...checkEach(
		isCount,
		'docSecurity totalTime pages words characters charactersWithSpaces lines paragraphs slides ' +
			'notes hiddenSlides mmClips',
	),
	...checkEach(isBool, 'scaleCrop linksUpToDate sharedDoc hyperlinksChanged'),
	titlesOfParts: (raw) => every(raw, 65_536, (v) => isText(v, 255)),
	headingPairs: (raw) =>
		every(raw, 64, (p) => isRecord(p) && isText(p.name, 255) && isCount(p.count)),
	custom: (raw) => every(raw, 4096, isCustom),
};

function encodeProperties(properties: WorkbookProperties): Record<string, unknown> {
	const out = clone(properties) as Record<string, unknown>;
	if (properties.custom) out.custom = clone(properties.custom.filter((p) => p.type !== 'raw'));
	return out;
}

function decodeProperties(
	raw: unknown,
	local: WorkbookProperties,
	refuse?: (field: string) => void,
): WorkbookProperties | undefined {
	if (!isRecord(raw)) return undefined;
	const out: Record<string, unknown> = {};
	for (const [key, value] of Object.entries(raw)) {
		if (pass({ [key]: value }, PROPERTIES) && isJson(value)) out[key] = clone(value);
		else refuse?.(`properties.${key}`);
	}
	if (out.custom) {
		const kept = (local.custom ?? []).filter((p) => p.type === 'raw');
		out.custom = [...(out.custom as CustomProperty[]), ...kept];
	}
	return out as WorkbookProperties;
}

function encodeLock(workbook: Workbook): Record<string, unknown> | undefined {
	const { structureLocked, workbookPasswordHash, workbookModernHash } = workbook;
	if (!structureLocked && !workbookPasswordHash && !workbookModernHash) return undefined;
	return {
		on: structureLocked === true,
		...(workbookPasswordHash !== undefined && { h: workbookPasswordHash }),
		...(workbookModernHash !== undefined && { m: clone(workbookModernHash) }),
	};
}

function applyLock(workbook: Workbook, raw: unknown): boolean {
	if (raw === undefined) {
		delete workbook.structureLocked;
		delete workbook.workbookPasswordHash;
		delete workbook.workbookModernHash;
		return true;
	}
	if (
		!isRecord(raw) ||
		!isBool(raw.on) ||
		!isJson(raw) ||
		(raw.h !== undefined && !isText(raw.h, 16)) ||
		(raw.m !== undefined && !isModernHash(raw.m))
	)
		return false;
	if (raw.on) workbook.structureLocked = true;
	else delete workbook.structureLocked;
	if (raw.h !== undefined) workbook.workbookPasswordHash = raw.h as string;
	else delete workbook.workbookPasswordHash;
	if (raw.m !== undefined) workbook.workbookModernHash = clone(raw.m) as ModernPasswordHash;
	else delete workbook.workbookModernHash;
	return true;
}

/** The properties somebody gave; the others are in every file that was saved once. */
const GIVEN = ['title', 'subject', 'keywords', 'description', 'category', 'custom'] as const;

/** Whether the workbook has settings a new one does not have. */
export const hasBook = (workbook: Workbook): boolean =>
	GIVEN.some((key) => workbook.properties[key]?.length) ||
	workbook.refMode === 'R1C1' ||
	!!encodeLock(workbook);

/** Writes the workbook settings where they differ; with `own`, only those the room has not got. */
export function writeBook(book: Y.Map<unknown>, workbook: Workbook, own = false): void {
	const put = (key: string, value: unknown) => {
		if (!own || !book.has(key)) setIfChanged(book, key, value);
	};
	put('props', encodeProperties(workbook.properties));
	put('lock', encodeLock(workbook));
	put('refMode', workbook.refMode ?? 'A1');
}

/** Reads the shared workbook settings (with `own`, only those it has); returns whether any changed. */
export function applyBook(
	book: Y.Map<unknown>,
	workbook: Workbook,
	refuse?: (field: string) => void,
	own = false,
): boolean {
	// Writers always write the properties: an empty map was never written (snapshot merges).
	if (book.size === 0) return false;
	let changed = false;
	const refMode = book.get('refMode');
	if (refMode === undefined || refMode === 'A1' || refMode === 'R1C1') {
		if ((refMode ?? 'A1') !== (workbook.refMode ?? 'A1')) {
			if (refMode === undefined) delete workbook.refMode;
			else workbook.refMode = refMode;
			changed = true;
		}
	} else refuse?.('refMode');
	const props = book.get('props');
	if (props !== undefined && !jsonEqual(props, encodeProperties(workbook.properties))) {
		const next = decodeProperties(props, workbook.properties, refuse);
		if (next) {
			workbook.properties = next;
			changed = true;
		} else refuse?.('properties');
	}
	const lock = book.get('lock');
	if (!jsonEqual(lock, encodeLock(workbook)) && !(own && lock === undefined)) {
		if (applyLock(workbook, lock)) changed = true;
		else refuse?.('lock');
	}
	return changed;
}
