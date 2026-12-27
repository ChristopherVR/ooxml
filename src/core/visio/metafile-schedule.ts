import { NS } from '../xml/index';
import type { VisioPackage } from './package';
import { indexedPart, related, visioXml } from './parts';
import { pictureMemory } from './picture-memory';
import { attribute, children } from './sheet';

/** The time one read of a drawing may spend on its metafiles, which its bitmaps use as well. */
export const VISIO_METAFILE_TIME = Object.freeze({
	/**
	 * On a computer four times slower than ours that is some 70 drawings and clip arts with three or
	 * four photos of two million pixels, which take 0.4 s each on ours. It does not count towards the deadline of the read (10 s), so a drawing is never refused for its pictures, and
	 * leaves 6 of the 15 seconds of the parsing worker for the rest of the drawing.
	 */
	totalMs: 9000,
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
/** A larger metafile holds a photo, which the first try is too short for. */
const FIRST_BYTES = 1024 * 1024;

export interface MetafileJob {
	part: string;
	size: number;
	/** The saved picture of an embedded object. */
	preview?: boolean;
	/** The most time it had so far, in this read or an earlier one. */
	tried?: number;
}

const isMetafileName = (part: string) => /\.[ew]mf$/i.test(part);

/** The metafiles of the masters and of the pages that are read, in the order of the document. */
export async function visioMetafileJobs(pkg: VisioPackage, most: number): Promise<MetafileJob[]> {
	const jobs = new Map<string, MetafileJob>();
	const add = (part: string, preview?: boolean) => {
		if (jobs.size < most && isMetafileName(part) && pkg.has(part) && !jobs.has(part))
			jobs.set(part, { part, size: pkg.getPartByteLength(part), ...(preview && { preview }) });
	};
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
			for (const rel of (await pkg.relationships(sheet)).values()) {
				if (rel.mode !== 'Internal') continue;
				if (rel.type === `${NS.r}/image`) add(rel.target);
				else if (rel.type === `${NS.r}/package` || rel.type === `${NS.r}/oleObject`)
					for (const saved of (await pkg.relationships(rel.target)).values())
						if (saved.type === `${NS.r}/image` && saved.mode === 'Internal')
							add(saved.target, true);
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
	const total = Math.min(VISIO_METAFILE_TIME.totalMs, pkg.maxRuntimeMs * VISIO_METAFILE_TIME.part);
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
