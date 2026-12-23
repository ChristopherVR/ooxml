import { sha256 } from '../../../digest/sha256';
import type { PptxChartData } from '../types';

export const hex = (bytes: Uint8Array): string =>
	Array.from(bytes, (byte) => byte.toString(16).padStart(2, '0')).join('');

export const digestOf = (text: string): string => hex(sha256(new TextEncoder().encode(text)));

/**
 * Tells whether chart data is still what its carried part says, so that a save can leave the part
 * as it was. The workbook is compared by nothing else: an edit of it changes the data too.
 */
export const chartDigest = (data: PptxChartData): string =>
	digestOf(
		JSON.stringify(data, (key, value: unknown) =>
			key === 'savedRevision' || key === 'embeddedWorkbookData' ? undefined : value,
		),
	);
