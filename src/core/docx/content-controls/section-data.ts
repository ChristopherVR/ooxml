// What the custom XML of a document's bound repeating sections allows. The save refuses an item it
// cannot give a node (`section-binding.ts`); asked before the edit, the user is told at once
// instead of at the next save.
import { openZip } from '../../opc/index';
import { sectionPath } from '../section-path';
import { findItemPart } from '../data-binding';
import type { DocumentModel } from '../model';
import type { PackageContext } from '../parse';
import { packageContextOf } from '../save-context';
import { boundSections, hasSchemaValues, sectionNodes } from '../section-binding';
import { parseXml } from '../xml';

/** Sections (by control id) whose items cannot be added (`'add'`), or neither added nor deleted. */
export type SectionDataLimits = ReadonlyMap<string, 'add' | 'all'>;

const known = new WeakMap<PackageContext, Promise<SectionDataLimits>>();

async function read({ original, sourceXml, zipLimits }: PackageContext) {
	const limits = new Map<string, 'add' | 'all'>();
	if (!/repeatingSection[\s/>]/.test(sourceXml)) return limits;
	const sections = boundSections(parseXml(sourceXml));
	if (!sections.size) return limits;
	const zip = await openZip(original, zipLimits);
	for (const [id, { binding, items }] of sections) {
		const part = await findItemPart(zip, binding.storeItemId);
		const file = part ? zip.file(part) : undefined;
		const path = sectionPath(binding);
		if (!file || !path) continue;
		const root = parseXml(await file.async('string')).documentElement;
		const nodes = sectionNodes(root, binding, path)?.nodes ?? [];
		if (nodes.length !== items.length) limits.set(id, 'all');
		else if (nodes.some(hasSchemaValues)) limits.set(id, 'add');
	}
	return limits;
}

/** The limits of the package `model` was loaded from; none for a new document. */
export function sectionDataLimits(model: DocumentModel): Promise<SectionDataLimits> {
	const context = packageContextOf(model);
	if (!context) return Promise.resolve(new Map());
	let limits = known.get(context);
	if (!limits) known.set(context, (limits = read(context)));
	return limits;
}
