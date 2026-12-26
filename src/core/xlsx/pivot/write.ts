import { RELATIONSHIP_TYPES } from '../../opc/index';
import { NS, buildXml, children, first, parseXml, relAttr } from '../../xml/index';
import { formatRange, parseRange } from '../address';
import type { PivotTable, Workbook } from '../model';
import type { SourceIndex } from '../read/package';
import { selfContainedXml } from '../read/xml-util';
import { PackageWriter, RelationshipSet } from '../write/package-writer';
import { relativeTarget } from '../write/drawing';
import { relinkPivotRules, type WrittenRules } from '../write/pivot-rules';
import { pivotCacheData, pivotCacheDefinitionXml, pivotCacheRecordsXml } from './cache-xml';
import { pivotTableXml } from './table-xml';
import { pivotChartTable, pivotComboIndices, pivotUsesPlotMapping } from './chart-binding';
import type { PivotChartFormats } from './chart-formats';
import { pivotOutputMatches } from './output-match';
import { addCacheSiblings, splitIdentities } from './write-sharing';

const TYPES = {
	table: 'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml',
	definition:
		'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml',
	records: 'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml',
};

/** Reports that cannot be laid out, and why the last of them cannot. */
export class UnwritablePivots extends Error {
	constructor(
		readonly pivots: ReadonlySet<PivotTable>,
		cause: unknown,
	) {
		super('A PivotTable cannot be laid out.', { cause });
	}
}

/** One save's part/cache identities. Unmodified and unsupported source parts remain verbatim. */
export class PivotWritePlan {
	private readonly tableParts = new Map<PivotTable, string>();
	readonly cachesXml: string | undefined;
	/** The slicer identity of the reports whose written cache does not have the one of the model. */
	readonly identities: ReadonlyMap<PivotTable, number | undefined>;
	constructor(
		writer: PackageWriter,
		workbook: Workbook,
		source: SourceIndex | undefined,
		bookPart: string,
		bookRels: RelationshipSet,
		reserved: ReadonlySet<string>,
		/** Gives a value field's number format its `numFmtId` in the workbook's styles. */
		numberFormatId?: (code: string) => number,
	) {
		const chartFormats = new Map<PivotTable, PivotChartFormats>();
		const rewrite = new Set<PivotTable>();
		for (const sheet of workbook.sheets)
			for (const drawing of sheet.drawings) {
				if (drawing.kind !== 'chart' || !drawing.chartSpace?.pivotSource) continue;
				const binding = pivotChartTable(workbook, drawing);
				if (!binding) continue;
				if (drawing.partName && (!binding.pivot.dirty || drawing.editBlocked)) continue;
				const formats = pivotUsesPlotMapping(drawing.chartSpace)
					? pivotComboIndices(drawing.chartSpace)
					: drawing.series.length;
				if (formats === undefined) continue;
				let entries = chartFormats.get(binding.pivot);
				if (!entries) chartFormats.set(binding.pivot, (entries = new Map()));
				entries.set(drawing.chartSpace.pivotSource.formatId, formats);
				if (!drawing.partName) rewrite.add(binding.pivot);
			}
		addCacheSiblings(workbook, rewrite);
		const sourceCaches = source?.text(bookPart)
			? children(
					first(parseXml(source.text(bookPart)!).documentElement, 'pivotCaches', NS.x) ??
						parseXml('<root/>').documentElement,
					'pivotCache',
					NS.x,
				)
			: [];
		const retained = new Set<number>();
		const owns = workbook.sheets.some((sheet) => sheet.pivotTables !== undefined);
		for (const sheet of workbook.sheets)
			if (source && sheet.partName)
				for (const rel of source.rels(sheet.partName).values()) {
					if (rel.type !== RELATIONSHIP_TYPES.pivotTable) continue;
					const part = source.target(sheet.partName, rel);
					if (!part) continue;
					const pivot = sheet.pivotTables?.find((entry) => entry.partName === part);
					if (
						(pivot && (pivot.dirty || rewrite.has(pivot))) ||
						(!pivot && sheet.preserved.get('source:pivotTables')?.includes(part))
					)
						continue;
					const xml = source.text(part);
					if (xml) retained.add(Number(parseXml(xml).documentElement.getAttribute('cacheId')));
				}
		const entries: string[] = [];
		for (const node of sourceCaches) {
			const id = Number(node.getAttribute('cacheId'));
			if (owns && !retained.has(id)) continue;
			const rid = relAttr(node, 'id');
			const rel = rid && source?.rels(bookPart).get(rid);
			const part = rel && source?.target(bookPart, rel);
			if (rel && rid && part) {
				bookRels.keep(rid, rel);
				writer.carry(part);
				entries.push(selfContainedXml(node));
			}
		}
		let cacheId =
			Math.max(
				-1,
				...sourceCaches
					.map((node) => Number(node.getAttribute('cacheId')))
					.filter((id) => Number.isInteger(id) && id >= 0),
			) + 1;
		// Reports that shared a cache when loaded share one again when their caches still match.
		const written = new Map<string, { definition: string; cacheId: number }>();
		/** Reports whose cells are not what they define: Excel is told to refresh them on opening. */
		const outdated = new Set<string | PivotTable>();
		const failed = new Set<PivotTable>();
		let cause: unknown;
		const plans: {
			pivot: PivotTable;
			cache: ReturnType<typeof pivotCacheData>;
			recordsXml: string;
			definitionXml: string;
		}[] = [];
		for (const sheet of workbook.sheets)
			for (const pivot of sheet.pivotTables ?? []) {
				if (pivot.partName && !pivot.dirty && !rewrite.has(pivot)) {
					this.tableParts.set(pivot, pivot.partName);
					continue;
				}
				try {
					const cache = pivotCacheData(pivot);
					// The records relationship is the cache part's only one, so its id is fixed.
					plans.push({
						pivot,
						cache,
						recordsXml: pivotCacheRecordsXml(pivot, cache),
						definitionXml: pivotCacheDefinitionXml(pivot, workbook, cache, 'rId1', numberFormatId),
					});
				} catch (error) {
					failed.add(pivot);
					cause = error;
				}
			}
		if (failed.size) throw new UnwritablePivots(failed, cause);
		const keyOf = ({ pivot, definitionXml, recordsXml }: (typeof plans)[number]) =>
			pivot.cacheId === undefined
				? undefined
				: `${pivot.cacheId}\u0000${definitionXml}\u0000${recordsXml}`;
		const planOf = new Map(plans.map((plan) => [plan.pivot, plan]));
		this.identities = splitIdentities(
			workbook,
			plans.map((plan) => plan.pivot),
			(pivot) => keyOf(planOf.get(pivot)!) ?? pivot.name,
		);
		for (const plan of plans)
			if (this.identities.has(plan.pivot)) {
				const { slicerCacheId: _id, ...bare } = plan.pivot;
				const id = this.identities.get(plan.pivot);
				plan.definitionXml = pivotCacheDefinitionXml(
					id === undefined ? bare : { ...bare, slicerCacheId: id },
					workbook,
					plan.cache,
					'rId1',
					numberFormatId,
				);
			}
		for (const sheet of workbook.sheets)
			for (const pivot of sheet.pivotTables ?? []) {
				const plan = planOf.get(pivot);
				if (plan && !pivotOutputMatches(sheet, pivot)) outdated.add(keyOf(plan) ?? pivot);
			}
		for (const plan of plans) {
			const { pivot, cache, recordsXml } = plan;
			const definitionXml = outdated.has(keyOf(plan) ?? pivot)
				? plan.definitionXml.replace('<pivotCacheDefinition ', '$&refreshOnLoad="1" ')
				: plan.definitionXml;
			const table =
				pivot.partName ?? writer.uniqueName((n) => `xl/pivotTables/pivotTable${n}.xml`, reserved);
			const key = keyOf(plan);
			let shared = key === undefined ? undefined : written.get(key);
			if (!shared) {
				const definition = writer.uniqueName(
					(n) => `xl/pivotCache/pivotCacheDefinition${n}.xml`,
					reserved,
				);
				const records = writer.uniqueName(
					(n) => `xl/pivotCache/pivotCacheRecords${n}.xml`,
					reserved,
				);
				const cacheRels = new RelationshipSet();
				const recordRel = cacheRels.add(
					`${NS.r}/pivotCacheRecords`,
					relativeTarget(definition, records),
				);
				writer.add(records, recordsXml, TYPES.records);
				writer.add(
					definition,
					recordRel === 'rId1'
						? definitionXml
						: definitionXml.replace(' r:id="rId1"', ` r:id="${recordRel}"`),
					TYPES.definition,
				);
				writer.rels(definition, cacheRels);
				const rid = bookRels.add(
					RELATIONSHIP_TYPES.pivotCacheDefinition,
					relativeTarget(bookPart, definition),
				);
				shared = { definition, cacheId: cacheId++ };
				entries.push(`<pivotCache cacheId="${shared.cacheId}" r:id="${rid}"/>`);
				if (key !== undefined) written.set(key, shared);
			}
			let xml: string;
			try {
				xml = pivotTableXml(
					pivot,
					shared.cacheId,
					cache,
					chartFormats.get(pivot),
					numberFormatId,
					source !== undefined,
				);
			} catch (error) {
				failed.add(pivot);
				cause = error;
				continue;
			}
			writer.add(table, xml, TYPES.table);
			const tableRels = new RelationshipSet();
			tableRels.add(
				RELATIONSHIP_TYPES.pivotCacheDefinition,
				relativeTarget(table, shared.definition),
			);
			writer.rels(table, tableRels);
			this.tableParts.set(pivot, table);
		}
		if (failed.size) throw new UnwritablePivots(failed, cause);
		this.cachesXml = owns
			? entries.length
				? `<pivotCaches>${entries.join('')}</pivotCaches>`
				: ''
			: undefined;
	}
	writeSheet(
		writer: PackageWriter,
		sheet: Workbook['sheets'][number],
		part: string,
		rels: RelationshipSet,
		rules: WrittenRules['links'],
	): void {
		for (const entry of sheet.carriedPivots ?? []) {
			if (!writer.has(entry.part)) continue;
			const xml = writer.source?.text(entry.part);
			if (!xml) continue;
			const document = parseXml(xml);
			let changed = relinkPivotRules(document.documentElement, rules);
			const node = first(document.documentElement, 'location', NS.x);
			const before = parseRange(node?.getAttribute('ref') ?? '');
			const { start, end } = entry.location;
			const ref = formatRange({ start: { ...start, row: start.row + entry.pageRows }, end });
			if (node && before && ref !== formatRange(before)) {
				node.setAttribute('ref', ref);
				changed = true;
			}
			if (changed) writer.replace(entry.part, buildXml(document));
		}
		for (const pivot of sheet.pivotTables ?? []) {
			const table = this.tableParts.get(pivot)!;
			writer.carry(table);
			if (pivot.conditionalFormats?.length) {
				const xml = parseXml(
					writer.keepsOriginal(table) ? writer.source!.text(table)! : String(writer.peek(table)),
				);
				if (relinkPivotRules(xml.documentElement, rules)) writer.replace(table, buildXml(xml));
			}
			rels.add(RELATIONSHIP_TYPES.pivotTable, relativeTarget(part, table));
		}
	}
}
