// The outline settings of a sheet (`sheetPr/outlinePr`): where the totals of a group stand, whether
// the outline symbols show and whether styles are applied. They are kept in the sheet's properties
// as read, so they are read from there and written back there.
import { NS, elements } from '../../xml/index';
import type { Worksheet } from '../model';
import { outerXml } from '../read/xml-util';
import { snapshotKey } from '../read/worksheet';
import { mergedAttrs } from '../write/attr-merge';
import { snapshotElement } from '../write/snapshot';
import { hasOnly, isRecord } from './checks';

/** The settings that are not the usual ones. */
export type Outline = Partial<Record<(typeof NAMES)[number], boolean>>;

const NAMES = ['applyStyles', 'summaryBelow', 'summaryRight', 'showOutlineSymbols'] as const;
const usual = (name: string): boolean => name !== 'applyStyles';

const read = new WeakMap<Worksheet, { xml: string | undefined; outline: Outline | undefined }>();

export function outlineOf(sheet: Worksheet): Outline | undefined {
	const xml = sheet.preserved.get(snapshotKey('sheetPr'))?.[0];
	const known = read.get(sheet);
	if (known && known.xml === xml) return known.outline;
	let outline: Outline | undefined;
	const source = xml?.includes('outlinePr') ? snapshotElement(sheet, 'sheetPr') : undefined;
	const node = source && elements(source).find((child) => child.localName === 'outlinePr');
	for (const name of NAMES) {
		const value = node?.getAttribute(name);
		if (!value) continue;
		const on = value === '1' || value === 'true';
		if (on !== usual(name)) (outline ??= {})[name] = on;
	}
	read.set(sheet, { xml, outline });
	return outline;
}

export const isOutline = (raw: unknown): raw is Outline =>
	isRecord(raw) &&
	hasOnly(raw, Object.fromEntries(NAMES.map((name) => [name, (v) => v === !usual(name)])));

export function setOutline(sheet: Worksheet, outline: Outline | undefined): void {
	const source = snapshotElement(sheet, 'sheetPr');
	const kept = source ? elements(source) : [];
	const part = (test: (name: string | null) => boolean): string =>
		kept
			.filter((child) => test(child.localName))
			.map((child) => outerXml(child))
			.join('');
	const values = NAMES.filter((name) => outline?.[name] !== undefined)
		.map((name) => ` ${name}="${outline?.[name] ? 1 : 0}"`)
		.join('');
	const attributes = mergedAttrs(source, {});
	const inner =
		part((name) => name === 'tabColor') +
		(values && `<outlinePr${values}/>`) +
		part((name) => name !== 'tabColor' && name !== 'outlinePr');
	const key = snapshotKey('sheetPr');
	if (inner || attributes)
		sheet.preserved.set(key, [`<sheetPr xmlns="${NS.x}"${attributes}>${inner}</sheetPr>`]);
	else sheet.preserved.delete(key);
}
