import { convertVisioMetafile, type VisioMetafileTreeConverter } from './convert-metafile';
import type { VisioForeignVector } from './foreign-vector';
import { NS } from '../xml/index';
import { inspectVisioEmfAdmission } from './emf-admission';
import type { MetafileFailure } from './metafile-image';
import {
	keptPicture,
	metafileShare,
	pictureMemory,
	VISIO_METAFILE_BYTES,
	VISIO_METAFILE_PIXELS,
	VISIO_PICTURE_TIME,
} from './picture-memory';
import type { VisioImage } from './model';
import type { VisioPackage } from './package';
import { children, type Report } from './sheet';

/** Inspection budgets across unique internal media parts, independently of ZIP/XML limits. */
export const VISIO_METAFILE_INSPECTION_LIMITS = Object.freeze({
	maxAssets: 32,
	maxTotalBytes: 32 * 1024 * 1024,
	maxTotalRecords: 100_000,
});
export const VISIO_METAFILE_CONVERSION_LIMITS = Object.freeze({
	maxAssets: 8,
	maxTotalBytes: 1024 * 1024,
});
/** Budgets for metafiles kept as pictures, across the document. */
export const VISIO_METAFILE_PICTURE_LIMITS = Object.freeze({
	maxAssets: 1024,
	maxTotalBytes: 64 * 1024 * 1024,
	maxTotalOutput: 32 * 1024 * 1024,
});
/** A drawn metafile: shapes of the scene for the simplest ones, an SVG picture for the others. */
export interface VisioDrawnMetafile {
	vector?: VisioForeignVector;
	image?: VisioImage;
	/** A notice says why there is neither. */
	leftOut?: true;
}
type Prepared = {
	notes: readonly Note[];
	/** Of the pictures inside `image`. */
	pixels?: number;
} & VisioDrawnMetafile;
type Note = { code: string; message: string };
interface State {
	bytes: number;
	records: number;
	results: Map<string, Promise<Prepared>>;
	conversionAssets: number;
	conversionBytes: number;
	pictureBytes: number;
	pictureOutput: number;
	picturePixels: number;
	tail: Promise<void>;
}
const states = new WeakMap<VisioPackage, State>();
/** Conversion is opt-in and must be hosted in a disposable worker with a parent-owned deadline. */
export async function inspectEmbeddedVisioMetafile(
	pkg: VisioPackage,
	sourcePart: string,
	foreignData: Element,
	report: Report,
	converter?: VisioMetafileTreeConverter,
): Promise<VisioDrawnMetafile | undefined> {
	const refs = children(foreignData, 'Rel');
	const id = refs.length === 1 ? refs[0]?.getAttributeNS(NS.r, 'id') : undefined;
	const rel = id ? (await pkg.relationships(sourcePart)).get(id) : undefined;
	if (!rel) {
		report('invalid-image-relationship', 'Metafile has no unambiguous relationship reference.');
		return;
	}
	if (rel.mode !== 'Internal') {
		report('external-image', 'External metafile relationships are not loaded.');
		return;
	}
	if (rel.type !== `${NS.r}/image`) {
		report('invalid-image-relationship', 'Metafile does not reference an image relationship.');
		return;
	}
	return inspectVisioMetafilePart(pkg, rel.target, report, converter);
}

/**
 * Inspect (and, with a converter, draw) one internal EMF part by name, under the same
 * per-document budgets: a picture's metafile or the stored preview of an embedded OLE object.
 */
export async function inspectVisioMetafilePart(
	pkg: VisioPackage,
	target: string,
	report: Report,
	converter?: VisioMetafileTreeConverter,
): Promise<VisioDrawnMetafile | undefined> {
	const rel = { target };
	let state = states.get(pkg);
	if (!state) {
		state = {
			bytes: 0,
			records: 0,
			conversionAssets: 0,
			conversionBytes: 0,
			pictureBytes: 0,
			pictureOutput: 0,
			picturePixels: 0,
			results: new Map(),
			tail: Promise.resolve(),
		};
		states.set(pkg, state);
	}
	let pending = state.results.get(rel.target);
	if (!pending) {
		const { maxAssets } = converter
			? VISIO_METAFILE_PICTURE_LIMITS
			: VISIO_METAFILE_INSPECTION_LIMITS;
		if (state.results.size >= maxAssets) {
			report(
				'emf-document-limit',
				'Additional metafile parts were not inspected because the document asset limit was reached.',
				{ part: rel.target },
			);
			return converter && { leftOut: true };
		}
		const current = state;
		pending = current.tail.then(() => prepare(pkg, rel.target, current, converter));
		// Reserve a unique slot before yielding; duplicate calls share the same promise.
		current.results.set(rel.target, pending);
		current.tail = pending.then(
			() => undefined,
			() => undefined,
		);
	}
	const prepared = await pending;
	for (const note of prepared.notes) report(note.code, note.message, { part: rel.target });
	return prepared;
}

type Failure = MetafileFailure | 'budget' | 'converter';
/** What the notice says about a metafile that is not drawn. The file keeps it in every case. */
const FAILURES: Readonly<Record<Failure, readonly [string, string]>> = {
	size: ['emf-picture-size', 'it is larger than 16 MiB'],
	time: ['emf-picture-time', 'drawing it took too long'],
	unreadable: ['emf-picture-unreadable', 'it could not be read'],
	output: ['emf-picture-output', 'drawn as SVG it would be too large'],
	pixels: ['emf-picture-pixels', 'the pictures in it have too many pixels'],
	content: ['emf-picture-content', 'it became more than a still picture'],
	converter: [
		'emf-picture-converter',
		'the part of the app that draws metafiles could not be loaded',
	],
	budget: [
		'emf-picture-budget',
		'the other metafiles of this drawing used the size or time set aside for them',
	],
};
const failed = (failure: Failure): Prepared => {
	const [code, reason] = FAILURES[failure];
	return { notes: [{ code, message: `This metafile is not shown: ${reason}.` }], leftOut: true };
};

/** Draws a part, or takes it from the last read of a drawing that is being edited. */
async function prepare(
	pkg: VisioPackage,
	part: string,
	state: State,
	converter?: VisioMetafileTreeConverter,
): Promise<Prepared> {
	if (!converter) return inspectPart(pkg, part, state);
	let refused: Prepared | undefined;
	const kept = await keptPicture(pkg, 'metafile', part, async () => {
		const { prepared, tried } = await drawPart(pkg, part, state, converter);
		// One left out for want of time gets another chance in the next read.
		if (!tried) refused = prepared;
		return tried ? prepared : undefined;
	});
	const size = kept?.image?.bytes.length ?? 0;
	const pixels = kept?.pixels ?? 0;
	if (
		size > VISIO_METAFILE_PICTURE_LIMITS.maxTotalOutput - state.pictureOutput ||
		pixels > VISIO_METAFILE_PIXELS.document - state.picturePixels
	)
		return failed('budget');
	state.pictureOutput += size;
	state.picturePixels += pixels;
	return kept ?? refused!;
}

async function drawPart(
	pkg: VisioPackage,
	part: string,
	state: State,
	converter: VisioMetafileTreeConverter,
): Promise<{ prepared: Prepared; tried: boolean }> {
	const prepared = await inspectPart(pkg, part, state, converter);
	if (prepared.vector) return { prepared, tried: true };
	const size = pkg.getPartByteLength(part);
	if (size > VISIO_METAFILE_BYTES) return { prepared: failed('size'), tried: true };
	const timeoutMs = metafileShare(pkg);
	if (size > VISIO_METAFILE_PICTURE_LIMITS.maxTotalBytes - state.pictureBytes || !timeoutMs)
		return { prepared: failed('budget'), tried: false };
	let convert: typeof import('./metafile-image').convertMetafileToImage;
	try {
		// Most drawings have no metafile, so this code loads with the converter's.
		({ convertMetafileToImage: convert } = await import('./metafile-image'));
		await converter.load?.();
	} catch {
		return { prepared: failed('converter'), tried: false };
	}
	state.pictureBytes += size;
	const bytes = await pkg.readBytes(part);
	const result = await timed(pkg, () => convert(bytes, converter, timeoutMs));
	if ('failure' in result)
		return {
			prepared: failed(result.failure),
			// Cut short by what the others left: that says nothing about this picture.
			tried: result.failure !== 'time' || timeoutMs === VISIO_PICTURE_TIME.metafileMs,
		};
	return {
		prepared: {
			notes: [
				{
					code: 'emf-picture-rendering',
					message: 'Metafile replayed as a picture; Microsoft Visio fidelity is not established.',
				},
			],
			image: result.image,
			pixels: result.pixels,
		},
		tried: true,
	};
}

/** Counts what `work` takes towards the time of the pictures. */
async function timed<T>(pkg: VisioPackage, work: () => Promise<T>): Promise<T> {
	const started = Date.now();
	try {
		return await work();
	} finally {
		pictureMemory(pkg).ms += Date.now() - started;
	}
}

async function inspectPart(
	pkg: VisioPackage,
	part: string,
	state: State,
	converter?: VisioMetafileTreeConverter,
): Promise<Prepared> {
	let notes: readonly Note[];
	const size = pkg.getPartByteLength(part);
	const remaining = VISIO_METAFILE_INSPECTION_LIMITS.maxTotalRecords - state.records;
	if (size > 4 * 1024 * 1024) {
		notes = [
			{
				code: 'emf-input-limit',
				message: 'Metafile bytes exceed the per-asset limit; the part was not inflated.',
			},
		];
	} else if (
		size > VISIO_METAFILE_INSPECTION_LIMITS.maxTotalBytes - state.bytes ||
		remaining <= 0
	) {
		notes = [
			{
				code: 'emf-document-limit',
				message:
					'Metafile inspection exceeded the aggregate byte or record limit; the part was not inflated.',
			},
		];
	} else {
		const bytes = await pkg.readBytes(part);
		state.bytes += bytes.byteLength;
		const result = inspectVisioEmfAdmission(bytes, { maxRecords: Math.min(20_000, remaining) });
		state.records += result.metrics.records;
		notes = result.diagnostics.map((note) => ({
			code: `emf-${note.code}`,
			message: `${note.message} Record ${note.recordType ?? 'header'} at byte ${note.offset}.`,
		}));
		if (result.omittedDiagnostics)
			notes = [
				...notes,
				{
					code: 'emf-diagnostics-truncated',
					message: `${result.omittedDiagnostics} additional metafile inspection diagnostics were omitted.`,
				},
			];
		if (result.status === 'admitted' && converter) {
			if (
				state.conversionAssets >= VISIO_METAFILE_CONVERSION_LIMITS.maxAssets ||
				bytes.byteLength > VISIO_METAFILE_CONVERSION_LIMITS.maxTotalBytes - state.conversionBytes
			) {
				return {
					notes: [
						{
							code: 'emf-conversion-document-limit',
							message: 'Metafile conversion exceeds the document asset or byte budget.',
						},
					],
				};
			}
			const timeoutMs = metafileShare(pkg);
			if (!timeoutMs) return failed('budget');
			state.conversionAssets++;
			state.conversionBytes += bytes.byteLength;
			const converted = await timed(pkg, () => convertVisioMetafile(bytes, converter, timeoutMs));
			if (converted.status === 'ok')
				return {
					notes: [
						{
							code: 'emf-limited-rendering',
							message:
								'Rendered the bounded EMF primitive subset; Microsoft Visio fidelity is not established.',
						},
					],
					vector: converted.vector,
				};
			return { notes: [{ code: `emf-${converted.code}`, message: converted.message }] };
		}
		if (result.status === 'admitted')
			notes = [
				...notes,
				{
					code: 'emf-rendering-disabled',
					message:
						'This metafile passes the narrow structural preflight, but vector conversion and fidelity are not enabled.',
				},
			];
	}
	return { notes };
}
