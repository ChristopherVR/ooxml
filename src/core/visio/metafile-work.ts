import { isHugePicture } from './metafile-cost';
import { isEmf, playedMetafile, viewOf, walkWmf } from './metafile-played';

/**
 * What the converter can draw in reasonable time. It looks at its deadline between records only, so
 * a single record that keeps it busy for minutes would take the whole drawing with it. The limits
 * are measured on pictures of 1500 by 1500 pixels: the largest figure of each kind stays between
 * one and two seconds.
 */
export const METAFILE_WORK_LIMITS = Object.freeze({
	/** Coordinate bytes of a figure whose time grows with its points: 65,000 points take 0.1 s. */
	plainFigure: 256 * 1024,
	/** A figure with a dashed or dotted line, cut dash by dash: 8,000 points take 0.3 s. */
	dashedFigure: 32 * 1024,
	/**
	 * A figure intersected with itself or with pixels: a clip path, a hatched or patterned fill, a
	 * raster operation. The time grows with the square of its points, 1 s for 2,000.
	 */
	crossedFigure: 8 * 1024,
	/** Each triangle of a gradient fill is painted pixel by pixel, 20 ms for a large one. */
	gradientTriangles: 64,
	/** Points around a path gradient times the millions of pixels painted: 2 s for 30. */
	pathGradient: 20,
	/**
	 * Figures mixed with what is under them (raster operations) times the millions of pixels of the
	 * picture, when worked out exactly: 1.5 s. The converter does that after the last record, where
	 * its deadline no longer holds, so past this the browser mixes them.
	 */
	exactRaster: 25,
	/** A metafile inside a picture is drawn in one go, so all of it counts as one figure. */
	nestedBytes: 4 * 1024 * 1024,
});
const LARGEST_SIDE = 2048;
/** Path gradients are painted at a lower resolution than this rather than left out. */
const SMALLEST_SIDE = 512;

const EMF_COMMENT = 70;
const PLUS_SIGNATURE = 0x2b464d45;
const PLUS_OBJECT = 0x4008;
/** Records with pixels, whose size says nothing about the points they draw. */
const EMF_BITMAPS = new Set([76, 77, 78, 79, 80, 81, 93, 94, 114, 116]);
const WMF_BITMAPS = new Set([
	0x0142, 0x01f9, 0x0626, 0x0922, 0x0940, 0x0b23, 0x0b41, 0x0d33, 0x0f43,
]);
const COPY_PEN = 13;

/** Thrown inside this module only, when a record would keep the converter busy. */
const SLOW = Symbol('slow metafile');

class Work {
	side = LARGEST_SIDE;
	/** Set for good once such a pen, brush or mode was made: restoring a state can bring it back. */
	crossed = false;
	dashed = false;
	/** The records since the first raster operation, which are at least the figures it mixes. */
	rasterFigures = 0;
	/** The figures and triangles so far of a metafile inside a picture. */
	private total = 0;
	private triangles = 0;
	constructor(readonly nested = false) {}

	figure(size: number, crossed = this.crossed): void {
		const limits = METAFILE_WORK_LIMITS;
		if (this.nested) size = this.total += size;
		if (
			size >
			(crossed ? limits.crossedFigure : this.dashed ? limits.dashedFigure : limits.plainFigure)
		)
			throw SLOW;
	}
	/** Takes note of a record that is no bitmap, and of the raster operation it may set. */
	record(operation: number | undefined): void {
		if (operation !== undefined && operation !== COPY_PEN) {
			if (this.nested) throw SLOW;
			this.crossed = true;
			this.rasterFigures++;
		} else if (this.rasterFigures) this.rasterFigures++;
	}
	gradient(triangles: number): void {
		if (this.nested) triangles = this.triangles += triangles;
		if (triangles > METAFILE_WORK_LIMITS.gradientTriangles) throw SLOW;
	}
	pathGradient(points: number): void {
		if (this.nested) throw SLOW;
		const side = Math.floor(1000 * Math.sqrt(METAFILE_WORK_LIMITS.pathGradient / points));
		if (side < SMALLEST_SIDE) throw SLOW;
		this.side = Math.min(this.side, side);
	}
	/** A JPEG or PNG in the place of a device-independent bitmap. */
	bitmap(view: DataView, header: number, bits: number, end: number): void {
		if (header + 20 > end || bits >= end) return;
		const compression = view.getUint32(header + 16, true);
		if (compression !== 4 && compression !== 5) return;
		if (isHugePicture(new Uint8Array(view.buffer, view.byteOffset + bits, end - bits))) throw SLOW;
	}
}

function brushWork(view: DataView, at: number, end: number, work: Work): void {
	if (at + 8 > end) return;
	// Windows ignores an object without its version; the converter tries to read it all the same.
	if (view.getUint32(at, true) >>> 12 !== 0xdbc01) throw SLOW;
	const type = view.getUint32(at + 4, true);
	if (type === 1) work.crossed = true;
	if (type !== 3 || at + 32 > end) return;
	// The colours around the edge, then the points or the path they belong to.
	const colors = view.getUint32(at + 28, true);
	const edge = at + 32 + colors * 4;
	const count = edge + (view.getUint32(at + 8, true) & 1 ? 8 : 0);
	work.pathGradient(Math.max(colors, count + 4 <= end ? view.getUint32(count, true) : 0));
}

/** Where the brush of a pen starts, behind the optional parts its flags announce. */
function penBrush(view: DataView, end: number): number {
	if (end < 20) return end;
	const flags = view.getUint32(8, true);
	const length = (at: number) => (at + 4 <= end ? view.getUint32(at, true) : 0);
	let at = 20 + (flags & 1 ? 24 : 0);
	// Caps, join, miter limit, dash style, dash cap and dash offset.
	for (let bit = 2; bit <= 128; bit *= 2) if (flags & bit) at += 4;
	if (flags & 0x100) at += 4 + Math.min(length(at), 1024) * 4;
	if (flags & 0x200) at += 4;
	if (flags & 0x400) at += 4 + Math.min(length(at), 1024) * 4;
	for (const cap of [0x800, 0x1000]) if (flags & cap) at += 4 + length(at);
	return at;
}

function objectWork(kind: number, bytes: Uint8Array, work: Work): void {
	const view = viewOf(bytes);
	const end = bytes.length;
	if (kind === 1) brushWork(view, 0, end, work);
	else if (kind === 2) {
		if (end >= 4 && view.getUint32(0, true) >>> 12 !== 0xdbc01) throw SLOW;
		brushWork(view, penBrush(view, end), end, work);
	} else if (kind === 5) {
		if (end < 16) return;
		if (view.getUint32(4, true) === 2) {
			const nested = playedMetafile(bytes.subarray(16));
			if (work.nested || end > METAFILE_WORK_LIMITS.nestedBytes) throw SLOW;
			measure(nested, new Work(true));
		} else if (end > 28 && isHugePicture(bytes.subarray(28))) throw SLOW;
	} else work.figure(end);
}

/** An object too large for one record, which continues in the next ones, also across comments. */
interface Continued {
	id: number;
	kind: number;
	bytes: Uint8Array;
	filled: number;
}

/** Walks the EMF+ records of one comment and returns the object that is still incomplete. */
function plusWork(
	view: DataView,
	start: number,
	end: number,
	work: Work,
	open: Continued | undefined,
): Continued | undefined {
	for (let at = start; at + 12 <= end;) {
		const size = view.getUint32(at + 4, true);
		if (size < 12 || size > end - at) return open;
		const flags = view.getUint16(at + 2, true);
		const id = flags & 0xff;
		const kind = (flags >>> 8) & 0x7f;
		if (view.getUint16(at, true) !== PLUS_OBJECT) work.figure(size);
		else {
			const length = Math.min(size - 12, view.getUint32(at + 8, true));
			let data = new Uint8Array(view.buffer, view.byteOffset + at + 12, length);
			const total = length >= 4 ? view.getUint32(at + 12, true) : 0;
			if (flags & 0x8000 && open?.id !== id) {
				// No more than the file can hold, whatever the record claims.
				open =
					total && total <= view.byteLength
						? { id, kind, bytes: new Uint8Array(total), filled: 0 }
						: undefined;
			}
			if (open?.id !== id) {
				if (!(flags & 0x8000)) objectWork(kind, data, work);
			} else {
				if (total === open.bytes.length) data = data.subarray(4);
				data = data.subarray(0, open.bytes.length - open.filled);
				open.bytes.set(data, open.filled);
				open.filled += data.length;
				// The last part comes with or without the mark.
				if (!(flags & 0x8000) || open.filled === open.bytes.length) {
					objectWork(open.kind, open.bytes, work);
					open = undefined;
				}
			}
		}
		at += size;
	}
	return open;
}

function emfWork(bytes: Uint8Array, work: Work): void {
	const view = viewOf(bytes);
	/** The records between BeginPath and EndPath make one figure, kept until the next path. */
	let path = 0;
	let recording = false;
	let open: Continued | undefined;
	for (let at = 0; at + 8 <= bytes.length;) {
		const type = view.getUint32(at, true);
		const size = view.getUint32(at + 4, true);
		if (size < 8 || size > bytes.length - at) return;
		const word = (index: number) => (index * 4 < size ? view.getUint32(at + index * 4, true) : 0);
		if (type === EMF_COMMENT) {
			if (size >= 16 && word(3) === PLUS_SIGNATURE)
				open = plusWork(view, at + 16, at + Math.min(size, 12 + word(2)), work, open);
		} else if (EMF_BITMAPS.has(type)) {
			if (type === 93 || type === 94) work.crossed = true;
			if (type === 80 || type === 81)
				work.bitmap(view, at + Math.min(size, word(12)), at + Math.min(size, word(14)), at + size);
		} else if (type === 118) {
			// Mode 2 fills triangles; the two others fill rectangles, which are gradients of the SVG.
			if (word(8) === 2) work.gradient(word(7));
			work.figure(size);
		} else {
			work.record(type === 20 ? word(2) : undefined);
			if (type === 39 && word(3) > 1) work.crossed = true;
			else if (type === 38 && word(3) & 15) work.dashed = true;
			else if (type === 95) {
				if (word(7) & 15) work.dashed = true;
				if (word(9) > 1) work.crossed = true;
			} else if (type === 59) {
				path = 0;
				recording = true;
			} else if (type === 60) recording = false;
			else if (type === 67) work.figure(path, true);
			else if (type >= 62 && type <= 66) work.figure(path);
			if (recording) path += size;
			work.figure(Math.max(size, recording ? path : 0));
		}
		at += size;
	}
}

function wmfWork(bytes: Uint8Array, work: Work): void {
	const view = viewOf(bytes);
	for (const { at, size, type } of walkWmf(view)) {
		const word = (index: number) =>
			6 + index * 2 < size ? view.getUint16(at + 6 + index * 2, true) : 0;
		if (type === 0x0142 || type === 0x01f9) work.crossed = true;
		else if (type === 0x02fc && word(0) > 1) work.crossed = true;
		else if (type === 0x02fa && word(0) & 15) work.dashed = true;
		if (type === 0x0f43 || type === 0x0d33) {
			const header = at + (type === 0x0f43 ? 28 : 24);
			if (header + 4 <= at + size)
				work.bitmap(view, header, header + view.getUint32(header, true), at + size);
		}
		if (!WMF_BITMAPS.has(type)) {
			work.record(type === 0x0104 ? word(0) : undefined);
			work.figure(size);
		}
	}
}

function measure(bytes: Uint8Array, work: Work): void {
	if (isEmf(bytes)) emfWork(bytes, work);
	else if (bytes.length >= 18) wmfWork(bytes, work);
}

/** How a metafile is to be drawn so that it takes reasonable time. */
export interface MetafileDrawing {
	/** The largest side of the picture, in pixels. */
	side: number;
	/** Whether raster operations can be worked out exactly on a picture of so many pixels. */
	exactRaster: (pixels: number) => boolean;
}

/**
 * How the converter draws this metafile in reasonable time, or undefined when one of its records
 * would keep it busy in any case. Records that cannot be followed are left to the converter, which
 * stops at them too.
 */
export function metafileDrawing(bytes: Uint8Array): MetafileDrawing | undefined {
	const work = new Work();
	try {
		measure(bytes, work);
	} catch (error) {
		if (error === SLOW) return undefined;
		throw error;
	}
	return {
		side: work.side,
		exactRaster: (pixels) =>
			(work.rasterFigures * pixels) / 1_000_000 <= METAFILE_WORK_LIMITS.exactRaster,
	};
}
