/**
 * One local scan per query, with one saved file in flight. The library passes its scoped
 * metadata in priority order. No file names, cloud credentials or storage handles cross the
 * worker boundary. A replacement query drops the old worker and any late IndexedDB reads.
 */
const MiB = 1024 * 1024;
const kinds = new Set(['docx', 'xlsx', 'pptx', 'vsdx']);
export const startWorker = () =>
	new Worker(new URL('./content-search-worker.js', import.meta.url), { type: 'module' });

/** A result belongs to exactly one stored copy, even if the library changed in another tab. */
export function sameSavedFile(file, doc) {
	return (
		!!doc &&
		!doc.parent &&
		doc.id === file.id &&
		doc.kind === file.kind &&
		doc.revision === file.revision &&
		doc.bytes?.byteLength === file.size
	);
}

export function createContentSearch(store, makeWorker = startWorker) {
	// Loading a format's modules is the expensive part of a short search. Briefly reuse an
	// idle worker after a successful scan. Detach every closure over the completed request.
	let stop, idle, expiry;
	function release() {
		idle?.terminate();
		idle = undefined;
	}
	function acquire() {
		clearTimeout(expiry);
		const worker = idle ?? makeWorker();
		idle = undefined;
		return worker;
	}
	// A new keystroke cancels work in flight, but can reuse modules from a completed scan.
	function interrupt() {
		stop?.();
		stop = undefined;
	}
	function cancel() {
		interrupt();
		clearTimeout(expiry);
		release();
	}

	/**
	 * Each update has a fresh Map of id -> { location, excerpt } in plain text. A partially
	 * searched file counts as checked. When done, checked + skipped equals total.
	 */
	function run(files, text, update) {
		stop?.();
		const term = text.trim();
		const queue = [];
		let total = 0;
		let remaining = 128 * MiB;
		if (term) {
			for (const file of files) {
				if (file.parent) continue;
				total++;
				if (
					queue.length >= 100 ||
					term.length > 256 ||
					!kinds.has(file.kind) ||
					!Number.isSafeInteger(file.size) ||
					file.size <= 0 ||
					file.size > Math.min(remaining, 32 * MiB)
				)
					continue;
				queue.push(file);
				remaining -= file.size;
			}
		}
		const matches = new Map();
		let checked = 0;
		let partial = 0;
		let index = 0;
		let timer, deadline, worker;
		let lastUpdate = 0;
		function close() {
			clearTimeout(timer);
			clearTimeout(deadline);
			worker?.terminate();
		}
		stop = close;
		function report(done) {
			lastUpdate = performance.now();
			const skipped = total - checked - (done ? 0 : queue.length - index);
			update({ matches: new Map(matches), checked, skipped, partial, total, done });
		}
		function finish() {
			if (stop !== close) return;
			if (index === queue.length && worker) {
				worker.onmessage = worker.onerror = worker.onmessageerror = null;
				idle = worker;
				worker = undefined;
				expiry = setTimeout(release, 20_000);
				close();
				stop = undefined;
			} else cancel();
			report(true);
		}
		function receive(result) {
			clearTimeout(timer);
			if (result) {
				checked++;
				if (result.partial) partial++;
				if (result.match) {
					const hit = result.passages
						? { ...result.match, passages: result.passages }
						: result.match;
					matches.set(queue[index].id, hit);
				}
			}
			index++;
			if (index === queue.length) return finish();
			// Keep long searches informative without rebuilding the library for every fast hit.
			if (performance.now() - lastUpdate >= 100) report(false);
			if (stop === close) void next();
		}
		async function next() {
			const current = index;
			const file = queue[current];
			timer = setTimeout(() => {
				worker?.terminate();
				worker = undefined;
				receive(null);
			}, 20_000);
			let doc;
			try {
				doc = await store.get(file.id);
			} catch {
				// A file may have been removed in another window since the library was listed.
			}
			if (stop !== close || current !== index) return;
			if (!sameSavedFile(file, doc)) return receive(null);
			try {
				const sender = (worker ??= acquire());
				sender.onmessage = (event) => {
					if (stop === close && current === index) receive(event.data);
				};
				sender.onerror = sender.onmessageerror = (event) => {
					event.preventDefault();
					if (stop === close && current === index) finish();
				};
				sender.postMessage({ kind: doc.kind, bytes: doc.bytes, term });
			} catch {
				// A blocked worker leaves name search available and the remaining files unsearched.
				finish();
			}
		}
		if (!queue.length) return finish();
		timer = setTimeout(() => {
			deadline = setTimeout(finish, 60_000);
			void next();
		}, 250);
		report(false);
	}
	return { run, interrupt, cancel };
}
