/**
 * The load-time (or last-saved) state of a chart's `PptxChartData`, kept so a save can tell an
 * untouched chart from an edited one and so the neutral writers can diff an edit against it.
 *
 * The state is its JSON with every binary payload (the embedded workbook, a `Uint8Array` or any
 * other `ArrayBuffer` view or buffer) cut out and kept as a byte copy: serialising a workbook as
 * JSON spells every byte as a `"n":v` member, which made the JSON of a chart with an embedded
 * workbook about twenty times larger and its serialisation most of a chart deck's load. Equality
 * stays exact: the JSON of everything else must match and every payload must match byte for byte.
 */
import type { PptxChartData } from '../../types';

/** The member a cut-out payload is replaced with; the value is the payload's index. */
const BYTES_KEY = '\u0000bytes';

export interface ChartDataBaseline {
	/** The JSON of the data, each binary payload replaced by `{ "\u0000bytes": index }`. */
	readonly json: string;
	/** Copies of the binary payloads, in the order the JSON reaches them. */
	readonly bytes: readonly Uint8Array[];
}

function viewBytes(value: ArrayBufferView | ArrayBuffer): Uint8Array {
	return ArrayBuffer.isView(value)
		? new Uint8Array(value.buffer, value.byteOffset, value.byteLength)
		: new Uint8Array(value);
}

function isBinary(value: unknown): value is ArrayBufferView | ArrayBuffer {
	return ArrayBuffer.isView(value) || value instanceof ArrayBuffer;
}

/** `JSON.stringify(data)` with each binary payload cut out into `bytes` (views, not copies). */
function stringifyCuttingBytes(data: unknown, bytes: Uint8Array[]): string {
	return JSON.stringify(data, (_key, value: unknown) => {
		if (!isBinary(value)) return value;
		bytes.push(viewBytes(value));
		return { [BYTES_KEY]: bytes.length - 1 };
	});
}

/** Record `data` as it is now; later edits to `data` or its payloads do not reach the record. */
export function chartDataBaseline(data: PptxChartData): ChartDataBaseline {
	const bytes: Uint8Array[] = [];
	const json = stringifyCuttingBytes(data, bytes);
	return { json, bytes: bytes.map((view) => view.slice()) };
}

function sameBytes(a: Uint8Array, b: Uint8Array): boolean {
	if (a.byteLength !== b.byteLength) return false;
	for (let i = 0; i < a.byteLength; i++) if (a[i] !== b[i]) return false;
	return true;
}

/** Whether `data` holds exactly what `baseline` recorded, binary payloads included. */
export function matchesChartDataBaseline(
	baseline: ChartDataBaseline | undefined,
	data: PptxChartData,
): boolean {
	if (!baseline) return false;
	const bytes: Uint8Array[] = [];
	if (stringifyCuttingBytes(data, bytes) !== baseline.json) return false;
	if (bytes.length !== baseline.bytes.length) return false;
	for (let i = 0; i < bytes.length; i++) {
		const recorded = baseline.bytes[i];
		const current = bytes[i];
		if (!recorded || !current || !sameBytes(recorded, current)) return false;
	}
	return true;
}

/** A fresh copy of the recorded data; binary payloads come back as `Uint8Array` copies. */
export function chartDataFromBaseline(baseline: ChartDataBaseline): PptxChartData {
	return JSON.parse(baseline.json, (_key, value: unknown) => {
		if (value === null || typeof value !== 'object') return value;
		const index = (value as Record<string, unknown>)[BYTES_KEY];
		if (typeof index !== 'number') return value;
		return baseline.bytes[index]?.slice() ?? value;
	}) as PptxChartData;
}

/** The baseline of `baseline`'s data after `edit` (part path remapping and the like). */
export function editChartDataBaseline(
	baseline: ChartDataBaseline,
	edit: (data: PptxChartData) => void,
): ChartDataBaseline {
	const data = chartDataFromBaseline(baseline);
	edit(data);
	return chartDataBaseline(data);
}
