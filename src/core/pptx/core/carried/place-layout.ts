/**
 * Put a layout that somebody in a shared session sent into the package, with its master and theme
 * unless the package has that very master.
 *
 * The texts are read as a file of this person would be (`layout-chain.ts`), and nothing is written
 * when they are not what was asked for. Names, kinds and content types come from here.
 *
 * @module core/carried/place-layout
 */
import JSZip from 'jszip';

import { relativePartTarget } from '../../../opc/clone-part-graph';
import { ensureRelationship } from '../../../opc/package';
import { relationshipsPartFor } from '../../../opc/relationships';
import { NS } from '../../../xml/index';
import { nextMasterLayoutId } from '../builders/sdk/master-layout-ids';
import type { PptxElement } from '../types';
import { createCopySource, deckRecord } from './copy-source';
import { readCarried } from './format';
import {
	layoutId,
	LAYOUT_ROOT,
	type LayoutTexts,
	MASTER_ROOT,
	masterId,
	readLayoutText,
	readMasterText,
	SLIDE_LAYOUT,
	SLIDE_MASTER,
} from './layout-chain';
import { readXmlPart } from './gather';
import { layoutPartKind } from './part-kinds';
import { Placer } from './place';
import { SourceFile } from './source-file';

/** More than these came from nobody's deck. */
const MAX_LAYOUTS = 400;
const MAX_MASTERS = 60;

const PRESENTATION = 'ppt/presentation.xml';
const MASTER_PART = /^ppt\/slideMasters\/slideMaster\d+\.xml$/u;
const ANY_LAYOUT = /^ppt\/slideLayouts\/[^/]+\.xml$/u;

export interface PlacedLayout {
	readonly layout: string;
	readonly master: string;
	/** What the lists of the master and of the presentation have for the new parts. */
	readonly layoutEntry: ListEntry;
	readonly masterEntry?: ListEntry | undefined;
}

export interface ListEntry {
	readonly id: string;
	readonly relationship: string;
}

/** `xml` with one more entry in a list of ids; `undefined` when it has no place for the list. */
function withEntry(
	xml: string,
	list: 'sldLayoutIdLst' | 'sldMasterIdLst',
	entry: ListEntry,
): string | undefined {
	const name = list.replace(/Lst$/u, '');
	const bound = /\sxmlns:r\s*=/u.test(xml) ? '' : ` xmlns:r="${NS.r}"`;
	const item = (prefix = ''): string =>
		`<${prefix}${name}${bound} id="${entry.id}" r:id="${entry.relationship}"/>`;
	const end = new RegExp(`</(\\w+:)?${list}\\s*>`, 'u');
	if (end.test(xml)) return xml.replace(end, (tag, prefix?: string) => item(prefix) + tag);
	const empty = new RegExp(`<(\\w+:)?${list}\\s*/>`, 'u');
	const whole = (prefix = ''): string => `<${prefix}${list}>${item(prefix)}</${prefix}${list}>`;
	if (empty.test(xml)) return xml.replace(empty, (_tag, prefix?: string) => whole(prefix));
	if (list === 'sldMasterIdLst') return undefined;
	// After the colour map (ECMA-376 Part 1, 19.3.1.42).
	const map = /<(\w+:)?clrMap\b[^>]*?(?:\/>|>[\s\S]*?<\/(?:\w+:)?clrMap\s*>)/u;
	return map.test(xml)
		? xml.replace(map, (tag, prefix?: string) => tag + whole(prefix))
		: undefined;
}

async function addToList(
	zip: JSZip,
	part: string,
	list: 'sldLayoutIdLst' | 'sldMasterIdLst',
	type: string,
	target: string,
): Promise<ListEntry | undefined> {
	const xml = await zip.file(part)?.async('string');
	if (!xml) return undefined;
	const entry = {
		id: String(await nextMasterLayoutId(zip)),
		relationship: await ensureRelationship(
			zip,
			relationshipsPartFor(part),
			type,
			relativePartTarget(part, target),
		),
	};
	const changed = withEntry(xml, list, entry);
	if (!changed || !readXmlPart(new TextEncoder().encode(changed))) return undefined;
	zip.file(part, changed);
	return entry;
}

async function placeRoot(
	zip: JSZip,
	text: string,
	root: string,
	type: string,
): Promise<string | undefined> {
	const read = readCarried(text);
	if (!read) return undefined;
	const { header, parts } = read;
	// No element has any of it, so there are no fields to look in.
	const placer = new Placer(
		{ zip, shared: true },
		{} as PptxElement,
		header,
		parts,
		new Map(),
		layoutPartKind,
	);
	return placer.put(root, type);
}

const fileOf = (zip: JSZip): SourceFile =>
	new SourceFile(
		createCopySource({ zip, removed: new Map(), pictures: new Map(), charts: new Map() }),
	);

async function place(zip: JSZip, sent: LayoutTexts): Promise<PlacedLayout | undefined> {
	const names = Object.keys(zip.files);
	const masters = names.filter((name) => MASTER_PART.test(name));
	if (names.filter((name) => ANY_LAYOUT.test(name)).length >= MAX_LAYOUTS) return undefined;
	const layoutText = await readLayoutText(sent.layoutText, sent);
	if (!layoutText) return undefined;
	const file = fileOf(zip);
	let master: string | undefined;
	for (const part of masters) if ((await masterId(file, part)) === sent.master) master ??= part;
	let masterEntry: ListEntry | undefined;
	if (!master) {
		const masterText = await readMasterText(sent.masterText, sent.master);
		if (!masterText || masters.length >= MAX_MASTERS) return undefined;
		master = await placeRoot(zip, masterText, MASTER_ROOT, SLIDE_MASTER);
		if (!master) return undefined;
		masterEntry = await addToList(zip, PRESENTATION, 'sldMasterIdLst', SLIDE_MASTER, master);
		if (!masterEntry) return undefined;
	}
	const layout = await placeRoot(zip, layoutText, LAYOUT_ROOT, SLIDE_LAYOUT);
	if (!layout) return undefined;
	await ensureRelationship(
		zip,
		relationshipsPartFor(layout),
		SLIDE_MASTER,
		relativePartTarget(layout, master),
	);
	const layoutEntry = await addToList(zip, master, 'sldLayoutIdLst', SLIDE_LAYOUT, layout);
	// What another person's file is saved on is exactly what was described.
	if (!layoutEntry || (await layoutId(fileOf(zip), layout, sent.master)) !== sent.layout)
		return undefined;
	return { layout, master, layoutEntry, ...(masterEntry && { masterEntry }) };
}

/**
 * Put the layout into `zip`, or find it there. `undefined`, with the package as it was, when it
 * cannot be. Callers see to it that nothing else changes the package meanwhile.
 */
export async function placeSharedLayout(
	zip: JSZip,
	sent: LayoutTexts,
): Promise<PlacedLayout | string | undefined> {
	const { layouts } = deckRecord(zip);
	for (const [part, ids] of layouts) if (ids.has(sent.layout) && zip.file(part)) return part;
	// On the side, so that the package never has half of it.
	const before = { ...zip.files };
	const copy = new JSZip();
	Object.assign(copy.files, before);
	const placed = await place(copy, sent);
	const changed = Object.entries(copy.files).filter(([name, file]) => before[name] !== file);
	if (!placed || changed.some(([name]) => zip.files[name] !== before[name])) return undefined;
	for (const [name, file] of changed) zip.files[name] = file;
	layouts.set(placed.layout, new Set([sent.layout]));
	return placed;
}
