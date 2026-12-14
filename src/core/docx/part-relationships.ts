// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Writes relationships added while applying edits to one package part (the document, a header,
// a footer or a notes part), plus the bytes and content types of newly inserted media.
import { bindSaveEnvironment, saveEnvironmentOf } from '../opc/reproducible';
import { relationshipsPartFor, resolvePartPath } from '../opc/index';
import type JSZip from 'jszip';
import type { PendingMediaPart } from './model';
import {
	buildRelationshipsXml,
	ensureContentTypeDefault,
	parseRelationships,
} from './package-parts';
import {
	RelationshipAllocator,
	scanUsedRelationshipIds,
	type NewRelationship,
} from './relationship-allocator';
import type { DocPrIdAllocator } from './docpr-ids';
import { ensureContentTypeOverride } from './zip-parts';
import type { XmlDocument } from './xml';
import { writeNewInkPart } from './ink-save';
import { createOfficeGuid } from '../crypto/uuid';
import { INK_RELATIONSHIP } from './ink';

const CONTENT_TYPES_PART = '[Content_Types].xml';
const extensionOf = (partName: string): string => partName.split('.').pop()?.toLowerCase() ?? '';

/** The relationships part for `partName`, e.g. word/_rels/header1.xml.rels. */
export { relationshipsPartFor };

/** The part a relationship of `source` names (relative to its folder, or absolute). */
export const resolvePartTarget = resolvePartPath;

/** `target` as a relationship target of `source`: relative when it is in the same folder or below. */
function relativeTarget(source: string, target: string): string {
	const folder = source.slice(0, source.lastIndexOf('/') + 1);
	return target.startsWith(folder) ? target.slice(folder.length) : `/${target}`;
}

/** An allocator that avoids every id already used by the part's XML or declared in its .rels. */
export async function allocatorForPart(
	zip: JSZip,
	partName: string,
	doc: XmlDocument,
	docPrIds?: DocPrIdAllocator,
): Promise<RelationshipAllocator> {
	// The story's writers draw their random ids from the save's source (`saveEnvironmentOf`).
	bindSaveEnvironment(doc, saveEnvironmentOf(zip));
	const declared = parseRelationships(
		await zip.file(relationshipsPartFor(partName))?.async('string'),
	);
	const allocator = new RelationshipAllocator(
		[...scanUsedRelationshipIds(doc), ...declared.keys()],
		docPrIds,
	);
	allocator.docPrIds.reserveFromDocument(doc);
	allocator.declare(declared);
	for (const [id, rel] of declared)
		if (rel.type === INK_RELATIONSHIP && rel.mode !== 'External')
			allocator.inkParts.set(id, resolvePartTarget(partName, rel.target));
	return allocator;
}

/** Adds `created` relationships to the part's .rels and writes any newly inserted media. */
export async function writeNewRelationships(
	zip: JSZip,
	partName: string,
	created: readonly NewRelationship[],
	pendingMedia?: ReadonlyMap<string, PendingMediaPart>,
): Promise<void> {
	if (!created.length) return;
	const relsPath = relationshipsPartFor(partName);
	const relationships = parseRelationships(await zip.file(relsPath)?.async('string'));
	// New charts write their own parts and content types first, so the content types read below include them.
	const chartTargets = new Map<string, string>();
	// The chart writer loads only when a new chart is saved.
	const charts = created.some((relationship) => relationship.chart || relationship.chartEx)
		? await import('./chart-save')
		: undefined;
	for (const relationship of created)
		if (relationship.chart && charts)
			chartTargets.set(
				relationship.id,
				relativeTarget(partName, await charts.writeNewChartPart(zip, relationship.chart)),
			);
		else if (relationship.chartEx && charts)
			chartTargets.set(
				relationship.id,
				relativeTarget(partName, await charts.writeNewChartExPart(zip, relationship.chartEx)),
			);
		else if (relationship.ink)
			chartTargets.set(
				relationship.id,
				relativeTarget(partName, await writeNewInkPart(zip, relationship.ink)),
			);
	// The data part of a diagram inserted in this session, with the diagram data writer, which
	// loads only then.
	const diagramData = created.some((relationship) => relationship.diagramData)
		? await import('./diagram-data-xml')
		: undefined;
	const ids = diagramData && saveEnvironmentOf(zip).ids;
	const contentOf = (relationship: NewRelationship): string | undefined =>
		relationship.content ??
		(relationship.diagramData && diagramData && ids
			? diagramData.insertedDiagramDataXml(relationship.diagramData, () => createOfficeGuid(ids))
			: undefined);
	let contentTypesXml = await zip.file(CONTENT_TYPES_PART)?.async('string');
	const overrides: NewRelationship[] = [];
	for (const relationship of created) {
		relationships.set(relationship.id, {
			id: relationship.id,
			target:
				chartTargets.get(relationship.id) ??
				(relationship.partName &&
				relationship.mode === 'Internal' &&
				resolvePartPath(partName, relationship.target) !== relationship.partName
					? relativeTarget(partName, relationship.partName)
					: relationship.target),
			mode: relationship.mode,
			type: relationship.type,
		});
		if (!relationship.partName) continue;
		if (relationship.overrideContentType) {
			const bytes =
				contentOf(relationship) ?? pendingMedia?.get(relationship.partName)?.bytes ?? undefined;
			if (bytes === undefined)
				throw new Error(`Missing content for newly inserted part: ${relationship.partName}`);
			zip.file(relationship.partName, bytes);
			overrides.push(relationship);
			continue;
		}
		const pending = pendingMedia?.get(relationship.partName);
		// A picture already in the package (a note moved to the other notes part) only needs
		// the relationship; its bytes and content type are there already.
		if (!pending && zip.file(relationship.partName)) continue;
		if (!pending)
			throw new Error(`Missing bytes for newly inserted media part: ${relationship.partName}`);
		if (/^word\/media\/merge-[0-9a-f]{64}\.(png|jpeg)$/.test(relationship.partName)) {
			const existing = await zip.file(relationship.partName)?.async('uint8array');
			if (existing) {
				if (
					existing.length !== pending.bytes.length ||
					existing.some((b, i) => b !== pending.bytes[i])
				)
					throw new Error('A merge picture would overwrite existing document media.');
				continue;
			}
		}
		zip.file(relationship.partName, pending.bytes);
		contentTypesXml = ensureContentTypeDefault(
			contentTypesXml,
			extensionOf(relationship.partName),
			pending.contentType,
		);
	}
	zip.file(relsPath, buildRelationshipsXml(relationships));
	if (contentTypesXml) zip.file(CONTENT_TYPES_PART, contentTypesXml);
	for (const { partName, overrideContentType } of overrides)
		if (partName && overrideContentType)
			await ensureContentTypeOverride(zip, partName, overrideContentType);
}
