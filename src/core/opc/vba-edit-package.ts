/**
 * The package-wide steps of a VBA project edit: the main part the product loaded becomes the
 * package's one main part, and every project relationship from any other part is taken out with
 * the project it names, so the edited package can only run what its main part declares.
 */
import { contentTypeForPart } from './content-types';
import { partNameKey } from './part-names';
import { RELATIONSHIP_TYPES } from './relationship-types';
import { isRelationshipsItem } from './relationships';
import {
	VBA_RELATIONSHIP_TYPES,
	isVbaSignatureRelationship,
	officeMainType,
} from './vba-content-types';
import type { PlanBuilder } from './vba-edit-plan';
import { MAIN_PART_RELATIONSHIPS, readPartRelationships } from './vba-part';

const VISIO_DOCUMENT = 'http://schemas.microsoft.com/visio/2010/relationships/document';

/**
 * Points the package's main-part relationship at `loaded`, the part the product read and saves,
 * replacing every other one; another main part it named loses its macro-enabled type.
 */
export async function adoptMainPart(plan: PlanBuilder, loaded: string): Promise<void> {
	const mains = (await readPartRelationships(plan.reader, plan.index, '', true)).filter(
		({ relationship }) => MAIN_PART_RELATIONSHIPS.has(relationship.type),
	);
	const product = officeMainType(contentTypeForPart(plan.types, loaded))?.product;
	const type =
		mains[0]?.relationship.type ??
		(product === 'visio' ? VISIO_DOCUMENT : RELATIONSHIP_TYPES.officeDocument);
	for (const { target } of mains) {
		const other = target ? plan.index.find(target) : undefined;
		if (!other || partNameKey(other) === partNameKey(loaded)) continue;
		const kind = officeMainType(contentTypeForPart(plan.types, other));
		if (kind?.macroEnabled && kind.macroFreeType) plan.setType(other, kind.macroFreeType);
	}
	await plan.relink('', (relationship) => MAIN_PART_RELATIONSHIPS.has(relationship.type), [
		{ type, target: loaded, mode: 'Internal' },
	]);
	plan.notice('main-part-restored');
}

/** The source part of a relationships item (`ppt/_rels/a.xml.rels` is `ppt/a.xml`, the root ''). */
const sourceOf = (relsItem: string): string | undefined => {
	const match = /^(.*\/)?_rels\/([^/]*)\.rels$/iu.exec(relsItem);
	return match ? `${match[1] ?? ''}${match[2]}` : undefined;
};

/**
 * Takes every project relationship out of every part but `mainPart` (whose own are the edit's),
 * and removes the projects they name with their data and signature parts, except `keep`.
 */
export async function stripForeignProjects(
	plan: PlanBuilder,
	mainPart: string | undefined,
	keep: string | undefined,
): Promise<void> {
	const mainKey = mainPart === undefined ? undefined : partNameKey(mainPart);
	const keepKey = keep === undefined ? undefined : partNameKey(keep);
	for (const relsItem of plan.reader.names) {
		if (!isRelationshipsItem(relsItem) || plan.removes.has(relsItem)) continue;
		const source = sourceOf(relsItem);
		if (source === undefined || partNameKey(source) === mainKey) continue;
		let relationships;
		try {
			relationships = await readPartRelationships(plan.reader, plan.index, source, true);
		} catch {
			continue; // Relationships no reader can parse relate nothing.
		}
		const projects = relationships.filter(
			({ relationship }) => relationship.type === VBA_RELATIONSHIP_TYPES.vbaProject,
		);
		if (!projects.length) continue;
		for (const { target } of projects) {
			const item = target ? plan.index.find(target) : undefined;
			if (item && partNameKey(item) !== keepKey && !plan.removes.has(item))
				await removeProject(plan, item);
		}
		await plan.relink(
			source,
			(relationship) => relationship.type === VBA_RELATIONSHIP_TYPES.vbaProject,
		);
		plan.notice('unreferenced-project-removed');
	}
}

async function removeProject(plan: PlanBuilder, item: string): Promise<void> {
	let related: { relationship: { type: string }; target: string }[] = [];
	try {
		related = await readPartRelationships(plan.reader, plan.index, item);
	} catch {
		// Its relationships part goes with it either way.
	}
	for (const { relationship, target } of related) {
		const part = plan.index.find(target);
		if (!part) continue;
		if (isVbaSignatureRelationship(relationship.type)) {
			plan.remove(part);
			plan.notice('signatures-removed');
		} else if (relationship.type === VBA_RELATIONSHIP_TYPES.wordVbaData) plan.remove(part);
	}
	plan.remove(item);
}
