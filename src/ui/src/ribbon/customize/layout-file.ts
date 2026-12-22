/** The file Customize Ribbon exports and imports: JSON that names its format, version and product. */
import { RIBBON_LAYOUT_LIMITS, isLayoutKey, isLayoutName, type RibbonLayout } from './layout';

export type RibbonProduct = 'word' | 'excel' | 'powerpoint' | 'visio';

const FORMAT = 'ooxml-ribbon-layout';
const VERSION = 1;
/** The largest file that is read. */
export const RIBBON_LAYOUT_FILE_LIMIT = 1_000_000;

/** Why a file was refused: it is not a layout file, or it is one of another product. */
export class RibbonLayoutFileError extends Error {
	constructor(readonly reason: 'invalid' | 'product') {
		super(reason === 'product' ? 'The layout is for another product' : 'Not a ribbon layout file');
		this.name = 'RibbonLayoutFileError';
	}
}

export const exportRibbonLayout = (product: RibbonProduct, layout: RibbonLayout): string =>
	`${JSON.stringify({ format: FORMAT, version: VERSION, product, layout }, undefined, '\t')}\n`;

type Json = Record<string, unknown>;

/** An object with exactly these members. */
function record(value: unknown, members: readonly string[]): Json {
	const names =
		value && typeof value === 'object' && !Array.isArray(value) ? Object.keys(value) : [];
	if (names.length !== members.length || !members.every((name) => names.includes(name)))
		throw new RibbonLayoutFileError('invalid');
	return value as Json;
}

function checkKeys(value: unknown): readonly string[] {
	if (
		!Array.isArray(value) ||
		value.length > RIBBON_LAYOUT_LIMITS.entries ||
		!value.every(isLayoutKey) ||
		new Set(value).size !== value.length
	)
		throw new RibbonLayoutFileError('invalid');
	return value;
}

function checkMap<T>(value: unknown, check: (entry: unknown) => T): Record<string, T> {
	const entries =
		value && typeof value === 'object' && !Array.isArray(value) ? Object.entries(value) : undefined;
	if (
		!entries ||
		entries.length > RIBBON_LAYOUT_LIMITS.entries ||
		!entries.every(([key]) => isLayoutKey(key))
	)
		throw new RibbonLayoutFileError('invalid');
	return Object.fromEntries(entries.map(([key, entry]) => [key, check(entry)]));
}

function checkName(value: unknown): string {
	if (!isLayoutName(value)) throw new RibbonLayoutFileError('invalid');
	return value;
}

/**
 * Reads a layout file. The file is untrusted: one with anything missing, unknown, too long or of
 * the wrong type is refused whole. Keys this release does not know are kept and change nothing.
 */
export function importRibbonLayout(product: RibbonProduct, text: string): RibbonLayout {
	if (text.length > RIBBON_LAYOUT_FILE_LIMIT) throw new RibbonLayoutFileError('invalid');
	let value: unknown;
	try {
		value = JSON.parse(text);
	} catch {
		throw new RibbonLayoutFileError('invalid');
	}
	const file = record(value, ['format', 'version', 'product', 'layout']);
	if (file.format !== FORMAT || file.version !== VERSION)
		throw new RibbonLayoutFileError('invalid');
	if (file.product !== product) throw new RibbonLayoutFileError('product');
	const layout = record(file.layout, [
		'hidden',
		'hiddenTabs',
		'tabs',
		'names',
		'groups',
		'commands',
	]);
	return {
		hidden: checkKeys(layout.hidden),
		hiddenTabs: checkKeys(layout.hiddenTabs),
		tabs: checkKeys(layout.tabs),
		names: checkMap(layout.names, checkName),
		groups: checkMap(layout.groups, checkKeys),
		commands: checkMap(layout.commands, checkKeys),
	};
}
