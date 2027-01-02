import { inspectEmf } from './emf-admission';
import { emfInputView } from './emf-admission-input';
import { emfFrameSize } from './metafile-played';
import {
	VISIO_EMF_CONVERSION_LIMITS,
	VISIO_EMF_CONVERSION_MAX_DIMENSION,
} from './emf-admission-types';
import {
	sanitizeVisioForeignVectorTree,
	VisioForeignVectorError,
	type VisioForeignVector,
	type VisioForeignVectorNode,
} from './foreign-vector';

/** Trusted package function, normally emf-converter's browser convertMetafileToSvgTree.
 * The host supplies the package so this format boundary cannot accidentally load Node codecs.
 * Invoke only inside a disposable worker with a parent-owned deadline and cancellation.
 */
export interface VisioMetafileTreeConverter {
	(
		bytes: ArrayBuffer,
		options: {
			/** What an EMF covers: its drawing (the default) or the frame its header declares. */
			viewport?: 'bounds' | 'frame';
			dpiScale: number;
			maxWidth: number;
			maxHeight: number;
			maxCanvasDimension: number;
			exactRasterOps?: boolean;
			nonScalingHairlines?: boolean;
			/** Write a text with places for its letters as one element, not one for each letter. */
			textPositionLists?: boolean;
			maxRecords?: number;
			timeoutMs?: number;
			includeSize: true;
			idPrefix: string;
		},
	): Promise<unknown>;
	/** Loads the converter, so that waiting for the network is not taken for a slow picture. */
	load?(): Promise<unknown>;
	/**
	 * Draws an EMF or WMF as a PNG, normally emf-converter's `convertMetafile`; null when it cannot
	 * be read. Used for the saved preview of an embedded object that has no admitted vector form.
	 */
	toPng?(
		bytes: Uint8Array,
		options: {
			dpiScale: number;
			maxWidth: number;
			maxHeight: number;
			maxCanvasDimension: number;
			maxRecords: number;
			timeoutMs: number;
		},
	): Promise<Uint8Array | null>;
}
export type VisioMetafileConversionResult =
	| { status: 'ok'; vector: VisioForeignVector }
	| {
			status: 'invalid' | 'unsupported' | 'budget-exceeded' | 'conversion-failed';
			code: string;
			message: string;
	  };
/** Package adapter, not a second EMF renderer. Never returns raw SVG or partial output.
 * Document import must explicitly inject the trusted converter in an isolated worker.
 * Post-conversion validation bounds retained output, not peak converter heap allocation.
 */
export async function convertVisioMetafile(
	input: Uint8Array,
	converter: VisioMetafileTreeConverter,
	timeoutMs = 2000,
): Promise<VisioMetafileConversionResult> {
	const source = emfInputView(input);
	if (!source)
		return { status: 'invalid', code: 'input', message: 'Expected fixed, unshared EMF bytes.' };
	if (source.byteLength > VISIO_EMF_CONVERSION_LIMITS.maxInputBytes)
		return {
			status: 'budget-exceeded',
			code: 'input-limit',
			message: 'Conversion input exceeds 256 KiB.',
		};
	// Intrinsic view access and a private copy avoid caller iterators, accessors and mutation
	// between inspection and the converter's first asynchronous continuation.
	const bytes = new Uint8Array(source.byteLength);
	bytes.set(new Uint8Array(source.buffer, source.byteOffset, source.byteLength));
	const hairlines: boolean[] = [];
	const admission = inspectEmf(bytes, VISIO_EMF_CONVERSION_LIMITS, hairlines);
	if (admission.status !== 'admitted') {
		const note = admission.diagnostics[0];
		return {
			status: admission.status,
			code: note?.code ?? 'admission',
			message: note?.message ?? 'Metafile did not pass bounded preflight.',
		};
	}
	const header = admission.header!;
	const maxDimension = VISIO_EMF_CONVERSION_MAX_DIMENSION;
	if (header.pixelWidth > maxDimension || header.pixelHeight > maxDimension)
		return {
			status: 'budget-exceeded',
			code: 'dimension-limit',
			message: 'Conversion dimensions exceed 2048 pixels.',
		};
	try {
		const tree = await converter(bytes.buffer, {
			// Visio stretches the frame over the shape, with whatever margin it has around the drawing.
			viewport: 'frame',
			dpiScale: 1,
			maxWidth: maxDimension,
			maxHeight: maxDimension,
			maxCanvasDimension: maxDimension,
			exactRasterOps: false,
			nonScalingHairlines: true,
			timeoutMs,
			includeSize: true,
			idPrefix: 'visio-emf-',
		});
		if (tree === null)
			return {
				status: 'conversion-failed',
				code: 'empty-output',
				message: 'Converter returned no vector output.',
			};
		const vector = sanitizeVisioForeignVectorTree(tree, {
			maxNodes: 2048,
			maxPathOperands: 20000,
			maxPathCommands: 10000,
			maxCharacters: 256 * 1024,
			maxExpandedNodes: 2048,
			maxExpandedOperands: 20000,
			maxExpandedCommands: 10000,
		});
		const frame = emfFrameSize(bytes) ?? { width: header.pixelWidth, height: header.pixelHeight };
		const fit = Math.min(1, maxDimension / Math.max(frame.width, frame.height));
		// The converter rounds the frame, which is saved in hundredths of a millimeter, to pixels.
		if (
			Math.abs(vector.width - frame.width * fit) > 2 ||
			Math.abs(vector.height - frame.height * fit) > 2
		)
			return {
				status: 'conversion-failed',
				code: 'dimension-mismatch',
				message: 'Converter output differs from the frame of the EMF.',
			};
		return { status: 'ok', vector: withLegacyHairlines(vector, hairlines) };
	} catch (error) {
		return {
			status:
				error instanceof VisioForeignVectorError && error.code === 'vector-limit'
					? 'budget-exceeded'
					: 'conversion-failed',
			code: error instanceof VisioForeignVectorError ? error.code : 'converter-error',
			message: 'Metafile conversion failed or produced inadmissible vector output.',
		};
	}
}

/**
 * emf-converter 5.1.3 draws the admitted solid primitives in record order, one stroke
 * per non-null pen. It writes both widths 0 and 1 as 1. Use the preflight selections
 * only for that output shape. Newer explicit markers take precedence over the whole list.
 */
function withLegacyHairlines(vector: VisioForeignVector, hairlines: boolean[]): VisioForeignVector {
	if (!hairlines.includes(true)) return vector;
	let index = 0;
	let matches = true;
	function mark(item: VisioForeignVectorNode): VisioForeignVectorNode {
		if (item.kind === 'group')
			return Object.freeze({ ...item, items: Object.freeze(item.items.map(mark)) });
		const { paint } = item;
		if (paint.stroke === 'none') return item;
		if (paint.hairline) matches = false;
		if (!hairlines[index++]) return item;
		if (paint.strokeWidth !== 1) matches = false;
		return Object.freeze({ ...item, paint: Object.freeze({ ...paint, hairline: true as const }) });
	}
	const items = vector.items.map(mark);
	return matches && index === hairlines.length
		? Object.freeze({ ...vector, items: Object.freeze(items) })
		: vector;
}
