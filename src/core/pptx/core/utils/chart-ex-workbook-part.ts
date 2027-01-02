// The workbook part of a ChartEx chart, as the loader and the save both look it up.
import type JSZip from 'jszip';
import {
	parseRelationships,
	relationshipsPartFor,
	resolvePartPath,
} from '../../../opc/relationships';
import type { PptxChartDataEditRefusal } from '../types/chart';

/** The embedded workbook that `relId` of the chart `part` names, or why there is none to edit. */
export async function chartExWorkbookPart(
	zip: JSZip,
	part: string,
	relId: string,
): Promise<{ part: string } | { refusal: PptxChartDataEditRefusal }> {
	const rels = parseRelationships(await zip.file(relationshipsPartFor(part))?.async('string'));
	const rel = rels.get(relId);
	if (rel?.mode === 'External') return { refusal: 'linkedWorkbook' };
	const target = rel?.type.endsWith('/package') ? resolvePartPath(part, rel.target) : undefined;
	return target !== undefined && zip.file(target)
		? { part: target }
		: { refusal: 'missingWorkbook' };
}
