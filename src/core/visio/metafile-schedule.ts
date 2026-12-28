import { NS } from '../xml/index';
import { VISIO_CHART_OBJECT_MAX_BYTES } from './edit-chart-object-commands';
import type { VisioPackage } from './package';
import { indexedPart, related, visioXml } from './parts';
import { pictureMemory } from './picture-memory';
import { readEmbeddedEquationPreview } from './prepare-equation-object';
import { attribute, child, children, yes } from './sheet';

/** The time one read of a drawing may spend on its metafiles, which its bitmaps use as well. */
export const VISIO_METAFILE_TIME = Object.freeze({
	/**
	 * On a computer four times slower than ours that is some 70 drawings and clip arts with six photos
	 * of two million pixels in 16 colors, or three to five in 24-bit color. It does not count towards
	 * the deadline of the read (10 s), so a drawing is never refused for its pictures, and leaves 6 of
	 * the 15 seconds of the parsing worker for the rest of the drawing.
	 */
	totalMs: 9000,
	/**
	 * What a read may have taken before without less time for its pictures. A large drawing on a slow
	 * computer takes long before and after them, and all has to fit in the time of the worker.
	 */
	aheadMs: 1000,
	/** Of the runtime a host allows, when that is less. */
	part: 0.9,
	/** The first try. Ordinary metafiles take 5 to 40 ms, and what they leave goes to the next. */
	firstMs: 100,
	firstMostMs: 400,
	/** The second try. The converter stops at it, also within a record. */
	fullMs: 2000,
	/** What all later reads of an edited drawing may spend on pictures that were late before. */
	againMs: 4000,
});
/**
 * A larger metafile may hold a photo. The converter encodes one in a single step, past the time of
 * the first try, and then has nothing to show for it.
 */
const FIRST_BYTES = 256 * 1024;

export interface MetafileJob {
	part: string;
	size: number;
	/** The saved picture of an embedded object. */
	preview?: boolean;
	/** The most time it had so far, in this read or an earlier one. */
	tried?: number;
}

/** The data of the foreign shapes of a master or page, groups included. */
function foreignData(sheet: Element): Element[] {
	return children(child(sheet, 'Shapes'), 'Shape').flatMap((shape) => {
		if (yes(attribute(shape, 'Del'))) return [];
		const own = child(shape, 'ForeignData');
		return [...(own ? [own] : []), ...foreignData(shape)];
	});
}

async function hasChart(pkg: VisioPackage, object: string): Promise<boolean> {
	if (pkg.getPartByteLength(object) > VISIO_CHART_OBJECT_MAX_BYTES) return false;
	// A zip stores the names of its parts as they are.
	return new TextDecoder('latin1').decode(await pkg.readBytes(object)).includes('xl/charts/');
}

/**
 * True for an object that is shown as the chart or the equations in it, not as its preview.
 * `charts` keeps the answers: many shapes may share one large workbook.
 */
async function drawsItself(
	pkg: VisioPackage,
	sheet: string,
	data: Element,
	object: string,
	charts: Map<string, boolean>,
): Promise<boolean> {
	if (yes(attribute(data, 'ShowAsIcon'))) return false;
	if (await readEmbeddedEquationPreview(pkg, sheet, data, () => undefined)) return true;
	let chart = charts.get(object);
	if (chart === undefined) charts.set(object, (chart = await hasChart(pkg, object)));
	return chart;
}

/** The metafile a foreign shape shows. */
async function metafileOf(
	pkg: VisioPackage,
	sheet: string,
	data: Element,
	charts: Map<string, boolean>,
): Promise<{ part: string; preview?: boolean } | undefined> {
	const type = attribute(data, 'ForeignType');
	const refs = children(data, 'Rel');
	const id = refs.length === 1 ? refs[0]!.getAttributeNS(NS.r, 'id') : undefined;
	const rel = id ? (await pkg.relationships(sheet)).get(id) : undefined;
	if (rel?.mode !== 'Internal') return undefined;
	if (type === 'EnhMetaFile' || type === 'MetaFile')
		return rel.type === `${NS.r}/image` ? { part: rel.target } : undefined;
	const zipped = rel.type === `${NS.r}/package`;
	if (type !== 'Object' || (!zipped && rel.type !== `${NS.r}/oleObject`)) return undefined;
	const saved = [...(await pkg.relationships(rel.target)).values()].find(
		(candidate) => candidate.type === `${NS.r}/image` && candidate.mode === 'Internal',
	);
	if (!saved || !/\.[ew]mf$/i.test(saved.target)) return undefined;
	if (zipped && (await drawsItself(pkg, sheet, data, rel.target, charts))) return undefined;
	return { part: saved.target, preview: true };
}

/**
 * The metafiles that the masters and the pages that are read show. One that cannot be read here is
 * left to the shape that shows it.
 */
export async function visioMetafileJobs(pkg: VisioPackage, most: number): Promise<MetafileJob[]> {
	const jobs = new Map<string, MetafileJob>();
	const charts = new Map<string, boolean>();
	const { pages } = pictureMemory(pkg);
	const document = await related(pkg, '', 'document');
	for (const [type, root, name] of [
		['masters', 'Masters', 'Master'],
		['pages', 'Pages', 'Page'],
	] as const) {
		const index = await related(pkg, document!, type, false);
		if (!index) continue;
		for (const node of children(await visioXml(pkg, index, root), name)) {
			if (type === 'pages' && pages && !pages.includes(attribute(node, 'ID') ?? '')) continue;
			const sheet = await indexedPart(pkg, index, node, name.toLowerCase());
			for (const data of foreignData(await visioXml(pkg, sheet, `${name}Contents`))) {
				const found = await metafileOf(pkg, sheet, data, charts).catch(() => undefined);
				if (!found || jobs.size >= most || jobs.has(found.part)) continue;
				jobs.set(found.part, { ...found, size: pkg.getPartByteLength(found.part) });
			}
		}
	}
	return [...jobs.values()];
}

/**
 * Draws every metafile with a short try first, the smallest first, so that slow ones do not take
 * the time of the others. Then those that were late get what is left, in the same order.
 *
 * `draw` returns false when its time was not enough; with 0 ms it only looks in the last read.
 * Returns the jobs that are still late.
 */
export async function drawInTurns(
	pkg: VisioPackage,
	kind: string,
	jobs: readonly MetafileJob[],
	draw: (job: MetafileJob, ms: number) => Promise<boolean>,
): Promise<MetafileJob[]> {
	const clock = pictureMemory(pkg);
	const { firstMs, firstMostMs, fullMs, againMs } = VISIO_METAFILE_TIME;
	const total =
		Math.min(VISIO_METAFILE_TIME.totalMs, pkg.maxRuntimeMs * VISIO_METAFILE_TIME.part) -
		Math.max(0, pkg.ownMs - VISIO_METAFILE_TIME.aheadMs);
	const share = (most: number) => Math.max(0, Math.floor(Math.min(most, total - clock.ms)));
	const keyOf = ({ part }: MetafileJob) => `late ${kind}\0${part}\0${pkg.printOf(part)}`;
	const attempt = async (job: MetafileJob, ms: number) => {
		if (await draw(job, ms)) return true;
		job.tried = Math.max(job.tried ?? 0, ms);
		return false;
	};

	const late: MetafileJob[] = [];
	const old = new Set<MetafileJob>();
	const begun = clock.ms;
	let count = 0;
	for (const job of [...jobs].sort((a, b) => a.size - b.size)) {
		const before = clock.last?.get(keyOf(job)) as number | undefined;
		if (before !== undefined) {
			old.add(job);
			job.tried = before;
		}
		const first = before === undefined && job.size <= FIRST_BYTES;
		if (first) count++;
		const saved = count * firstMs - (clock.ms - begun);
		const most = Math.min(firstMostMs, Math.max(firstMs, saved));
		if (!(await attempt(job, first ? share(most) : 0))) late.push(job);
	}

	const { cache } = clock;
	const spent = () => cache?.againMs ?? 0;
	const most = (clock.againMost ??= Math.min(againMs, spent() + fullMs));
	const rest: MetafileJob[] = [];
	// Of those from an earlier read, first the ones that had the least time.
	const before = (job: MetafileJob) => (old.has(job) ? job.tried! : 0);
	for (const job of late.sort((a, b) => before(a) - before(b))) {
		const again = cache && old.has(job);
		const ms = share(fullMs);
		const started = clock.ms;
		// An earlier read's gets all of a second try or none, so that it is decided after it.
		const may = again ? ms === fullMs && spent() + ms <= most : ms > job.tried!;
		const done = may && (await attempt(job, ms));
		if (again) cache.againMs = spent() + Math.min(ms, clock.ms - started);
		if (!done) rest.push(job);
	}
	for (const job of rest) {
		clock.now?.set(keyOf(job), job.tried);
		if (spent() + fullMs <= againMs) (clock.open ??= new Set()).add(job.part);
	}
	return rest;
}

/** Counts what `work` takes towards the time of the pictures, and not towards that of the read. */
export async function timed<T>(pkg: VisioPackage, work: () => Promise<T>): Promise<T> {
	const started = Date.now();
	try {
		return await work();
	} finally {
		const took = Date.now() - started;
		pictureMemory(pkg).ms += took;
		pkg.pausedMs += took;
	}
}
