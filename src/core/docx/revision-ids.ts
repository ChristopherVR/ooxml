// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Word requires decimal revision ids (`w:ins/@w:id`, `w:del/@w:id`, …; ST_DecimalNumber).
import type { DocumentModel, Paragraph, Revision, Table } from './model';
import {
	documentRevisionBlockLists,
	mapBlockParagraphs,
	mapDocumentRevisionParagraphs,
} from './document-paragraphs';
import { tablePropertyRevisions } from './property-revisions';
import { withRenumberedRuns } from './text-anchors';

const DECIMAL_ID = /^\d{1,9}$/;

/**
 * Renumbers editor-minted revision ids (such as `dve-rev-…`) to unused decimals, consistently
 * wherever a revision appears, after the largest id in the source XML (`reservedMax`) and in the
 * model. Returns the model unchanged when every id is already decimal.
 */
export function numberRevisionIds(model: DocumentModel, reservedMax = -1): DocumentModel {
	const ids = new Set<string>();
	const collect = (revision: Revision | undefined) => revision && ids.add(revision.id);
	for (const blocks of documentRevisionBlockLists(model))
		mapBlockParagraphs(blocks, (paragraph) => {
			collect(paragraph.markRevision);
			collect(paragraph.markInsertion);
			collect(paragraph.formatRevision);
			collect(paragraph.numberingRevision);
			for (const run of paragraph.runs) {
				collect(run.revision);
				collect(run.insertion);
				collect(run.formatRevision);
			}
			return paragraph;
		});
	for (const table of documentTables(model)) {
		for (const row of table.rowProperties ?? []) {
			collect(row.revision);
			collect(row.insertion);
		}
		for (const row of table.rows) for (const cell of row) collect(cell.cellRevision);
		tablePropertyRevisions(table).forEach(collect);
	}
	for (const section of model.sections ?? []) collect(section.formatRevision);
	const invalid = [...ids].filter((id) => !DECIMAL_ID.test(id));
	if (!invalid.length) return model;
	let next =
		Math.max(
			reservedMax,
			...[...ids].filter((id) => DECIMAL_ID.test(id)).map(Number),
			...(model.comments ?? []).map((comment) => Number(comment.id)).filter(Number.isSafeInteger),
		) + 1;
	const renamed = new Map(invalid.map((id) => [id, String(next++)]));
	const rename = <T extends Revision | undefined>(revision: T): T =>
		revision && renamed.has(revision.id)
			? { ...revision, id: renamed.get(revision.id)! }
			: revision;
	const paragraph = (block: Paragraph): Paragraph => ({
		...withRenumberedRuns(
			block,
			block.runs.map((run) => ({
				...run,
				...(run.revision ? { revision: rename(run.revision) } : {}),
				...(run.insertion ? { insertion: rename(run.insertion) } : {}),
				...(run.formatRevision ? { formatRevision: rename(run.formatRevision) } : {}),
			})),
		),
		...(block.markRevision ? { markRevision: rename(block.markRevision) } : {}),
		...(block.markInsertion ? { markInsertion: rename(block.markInsertion) } : {}),
		...(block.formatRevision ? { formatRevision: rename(block.formatRevision) } : {}),
		...(block.numberingRevision ? { numberingRevision: rename(block.numberingRevision) } : {}),
	});
	const result = mapDocumentRevisionParagraphs(model, paragraph);
	// mapDocumentRevisionParagraphs copies every table, so its row properties can be replaced in place.
	for (const table of documentTables(result)) {
		if (table.rowProperties?.some((row) => row.revision))
			table.rowProperties = table.rowProperties.map((row) =>
				row.revision
					? {
							...row,
							revision: rename(row.revision),
							...(row.insertion && { insertion: rename(row.insertion) }),
						}
					: row,
			);
		if (
			tablePropertyRevisions(table).some((revision) => renamed.has(revision.id)) ||
			table.rows.some((row) =>
				row.some((cell) => cell.cellRevision && renamed.has(cell.cellRevision.id)),
			)
		)
			renameTableProperties(table, rename);
	}
	if (result.sections?.some((section) => section.formatRevision))
		result.sections = result.sections.map((section) =>
			section.formatRevision
				? { ...section, formatRevision: rename(section.formatRevision) }
				: section,
		);
	return result;
}

/** Renames a copied table's property and cell revisions in place. */
function renameTableProperties(
	table: Table,
	rename: <T extends Revision | undefined>(revision: T) => T,
): void {
	if (table.formatRevision) table.formatRevision = rename(table.formatRevision);
	if (table.gridRevision) table.gridRevision = rename(table.gridRevision);
	if (table.rowProperties)
		table.rowProperties = table.rowProperties.map((row) => ({
			...row,
			...(row.formatRevision ? { formatRevision: rename(row.formatRevision) } : {}),
			...(row.exceptionsRevision ? { exceptionsRevision: rename(row.exceptionsRevision) } : {}),
		}));
	table.rows = table.rows.map((row) =>
		row.map((cell) => ({
			...cell,
			...(cell.formatRevision && { formatRevision: rename(cell.formatRevision) }),
			...(cell.cellRevision && { cellRevision: rename(cell.cellRevision) }),
		})),
	);
}

/** Every table of every story, with row revisions to number. */
function documentTables(model: DocumentModel): Table[] {
	return documentRevisionBlockLists(model).flatMap((blocks) =>
		blocks.filter((block): block is Table => block.type === 'table'),
	);
}

/** The largest decimal `w:id` in a part's XML, so new ids never collide with existing markers. */
export function maxWordId(xml: string | undefined): number {
	let max = -1;
	for (const match of xml?.matchAll(/\bw:id="(\d{1,9})"/g) ?? [])
		max = Math.max(max, Number(match[1]));
	return max;
}
