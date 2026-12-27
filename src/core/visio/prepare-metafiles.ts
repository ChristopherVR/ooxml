import { convertVisioMetafile, type VisioMetafileTreeConverter } from './convert-metafile';
import type { VisioForeignVector } from './foreign-vector';
import { NS } from '../xml/index';
import { inspectVisioEmfAdmission } from './emf-admission';
import type { MetafileFailure } from './metafile-image';
import { attemptPreview } from './metafile-preview';
import {
	drawInTurns,
	timed,
	VISIO_METAFILE_TIME,
	visioMetafileJobs,
	type MetafileJob,
} from './metafile-schedule';
import { keptPicture, VISIO_METAFILE_BYTES, VISIO_METAFILE_PIXELS } from './picture-memory';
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
	/** What was learned of a part before its time was up, so that it counts once. */
	inspected: Map<string, Prepared & { simple?: boolean }>;
	/** The code that draws, once it is needed. */
	draw?: Promise<typeof import('./metafile-image').convertMetafileToImage | undefined>;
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
			inspected: new Map(),
		};
		states.set(pkg, state);
		if (converter) {
			// All at once, so that the slow ones among them do not take the time of the others.
			const all = state;
			const { maxAssets } = VISIO_METAFILE_PICTURE_LIMITS;
			all.tail = pkg.unrecorded(async () => {
				const jobs = await visioMetafileJobs(pkg, maxAssets).catch(() => []);
				await drawAll(pkg, jobs, all, converter);
			});
		}
	}
	if (converter) {
		await state.tail;
		// The read depends on this part, also when it was drawn ahead. Not earlier: what is read
		// ahead is not recorded, and nor would this be meanwhile.
		pkg.has(rel.target);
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
		pending = current.tail.then(async () => {
			if (!converter) return inspectPart(pkg, rel.target, current);
			const job = { part: rel.target, size: pkg.getPartByteLength(rel.target) };
			await drawAll(pkg, [job], current, converter);
			// Replaced by the result, or by what went wrong.
			return current.results.get(rel.target)!;
		});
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

/** Draws the parts, or takes them from the last read of a drawing that is being edited. */
async function drawAll(
	pkg: VisioPackage,
	jobs: readonly MetafileJob[],
	state: State,
	converter: VisioMetafileTreeConverter,
): Promise<void> {
	const settle = (part: string, prepared: Prepared) =>
		void state.results.set(part, Promise.resolve(prepared));
	const draw = async (job: MetafileJob, ms: number) => {
		const { part } = job;
		let refused: Prepared | undefined;
		const kept = await keptPicture(pkg, 'metafile', part, async () => {
			const prepared = await drawPart(pkg, job, state, converter, ms);
			// Not the fault of the picture, so the next read tries again.
			if (prepared === 'converter' || prepared === 'budget') refused = failed(prepared);
			else return prepared;
		});
		const prepared = kept ?? refused;
		if (!prepared) return false;
		// Pixels take as long as shapes, so one that was too slow waits for its turn after the others.
		const pixelsMayDo = prepared.leftOut && prepared.notes[0]?.code !== FAILURES.time[0];
		if (job.preview && pixelsMayDo && !(await attemptPreview(pkg, job, converter, ms)))
			return false;
		const size = prepared.image?.bytes.length ?? 0;
		const pixels = prepared.pixels ?? 0;
		const fits =
			size <= VISIO_METAFILE_PICTURE_LIMITS.maxTotalOutput - state.pictureOutput &&
			pixels <= VISIO_METAFILE_PIXELS.document - state.picturePixels;
		if (fits) {
			state.pictureOutput += size;
			state.picturePixels += pixels;
		}
		settle(part, fits ? prepared : failed('budget'));
		return true;
	};
	const late = await drawInTurns(pkg, 'metafile', jobs, async (job, ms) => {
		try {
			return await draw(job, ms);
		} catch (error) {
			// A damaged part matters only to a shape that shows it.
			const unread = Promise.reject<Prepared>(error);
			unread.catch(() => undefined);
			state.results.set(job.part, unread);
			return true;
		}
	});
	for (const { part, tried } of late) settle(part, failed(tried ? 'time' : 'budget'));
}

/** Undefined when `ms` was not enough. */
async function drawPart(
	pkg: VisioPackage,
	{ part, size }: MetafileJob,
	state: State,
	converter: VisioMetafileTreeConverter,
	ms: number,
): Promise<Prepared | 'converter' | 'budget' | undefined> {
	if (size > VISIO_METAFILE_BYTES) return failed('size');
	if (!ms) return undefined;
	const late = () => (ms >= VISIO_METAFILE_TIME.fullMs ? failed('time') : undefined);
	let known = state.inspected.get(part);
	if (!known) {
		if (size > VISIO_METAFILE_PICTURE_LIMITS.maxTotalBytes - state.pictureBytes) return 'budget';
		state.pictureBytes += size;
		known = await inspectPart(pkg, part, state, true);
		state.inspected.set(part, known);
	}
	state.draw ??= (async () => {
		try {
			// Most drawings have no metafile, so this code loads with the converter's.
			const { convertMetafileToImage } = await import('./metafile-image');
			await converter.load?.();
			return convertMetafileToImage;
		} catch {
			return undefined;
		}
	})();
	const convert = await state.draw;
	if (!convert) return 'converter';
	const bytes = await pkg.readBytes(part);
	if (known.simple) {
		const started = Date.now();
		const converted = await timed(pkg, () => convertVisioMetafile(bytes, converter, ms));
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
		if (Date.now() - started >= ms) return late();
	}
	const result = await timed(pkg, () => convert(bytes, converter, ms));
	if ('failure' in result) return result.failure === 'time' ? late() : failed(result.failure);
	return {
		notes: [
			{
				code: 'emf-picture-rendering',
				message: 'Metafile replayed as a picture; Microsoft Visio fidelity is not established.',
			},
		],
		image: result.image,
		pixels: result.pixels,
	};
}

async function inspectPart(
	pkg: VisioPackage,
	part: string,
	state: State,
	draws = false,
): Promise<Prepared & { simple?: boolean }> {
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
		if (result.status === 'admitted' && draws) {
			// Simple enough to become shapes, as far as there may be more of those.
			const simple =
				state.conversionAssets < VISIO_METAFILE_CONVERSION_LIMITS.maxAssets &&
				bytes.byteLength <= VISIO_METAFILE_CONVERSION_LIMITS.maxTotalBytes - state.conversionBytes;
			if (simple) {
				state.conversionAssets++;
				state.conversionBytes += bytes.byteLength;
			}
			return { notes, simple };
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
