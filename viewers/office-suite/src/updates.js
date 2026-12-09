/**
 * Service-worker registration and the update signal, shared by boot.js (the start chooser) and
 * pwa.js (the workspace). Every shell asset is versioned and sw.js is fetched with no cache, so an
 * update is noticed on the next check: at load, when the tab becomes visible, hourly, or when the
 * user asks. The new worker takes over at once (see scripts/pwa/service-worker.js); what the
 * window does then is up to the caller: reload, or offer a reload.
 *
 * The worker is registered three seconds after the page has loaded, so its install never competes
 * with the page's own downloads, and it is told which files the page loaded before it took
 * control, so those are kept for offline use too.
 */
import { suiteBase } from './product.js';

/** The build this page was served from (scripts/suite/build-pwa.mjs writes the meta). */
export const buildStamp =
	document.querySelector('meta[name="ooxml-build"]')?.getAttribute('content') ?? '';
const supported = 'serviceWorker' in navigator && /^https?:$/.test(location.protocol);
const CHECK_INTERVAL = 60 * 60 * 1000;
/** How long after the load event the worker registers. */
const IDLE_DELAY = 3000;
let registration;
const listeners = new Set();
let hadController = supported && !!navigator.serviceWorker.controller;

/** Registers the worker once and keeps checking for a newer build. Resolves to the registration. */
export function registerWorker() {
	if (!supported) return Promise.resolve(null);
	registration ??= navigator.serviceWorker
		.register(new URL('sw.js', suiteBase), { scope: suiteBase.pathname, updateViaCache: 'none' })
		.then((reg) => {
			document.addEventListener('visibilitychange', () => {
				if (document.visibilityState === 'visible') void reg.update().catch(() => {});
			});
			setInterval(() => void reg.update().catch(() => {}), CHECK_INTERVAL);
			// The files this page loaded before the worker ran, so they are kept for offline use too
			// (service-worker.js keeps only this build's files, checked against their hashes).
			void navigator.serviceWorker.ready.then(({ active }) =>
				active?.postMessage({
					type: 'ooxml-loaded',
					urls: performance.getEntriesByType('resource').map(({ name }) => name),
				}),
			);
			return reg;
		})
		.catch((error) => {
			// Share the in-flight attempt, but let an explicit retry recover from a failure.
			registration = undefined;
			throw error;
		});
	return registration;
}

/**
 * Registers the worker `IDLE_DELAY` after the load event, so its install never competes with what
 * the page loads first; `failed` runs if it cannot. The install saves only the shell and the
 * workspace's startup code, which the page has already downloaded, so an editor still opening
 * then is not slowed down. boot.js and pwa.js both call it; the worker registers once.
 */
export function scheduleWorker(failed = () => {}) {
	const later = () => setTimeout(() => registerWorker().catch(failed), IDLE_DELAY);
	if (document.readyState === 'complete') later();
	else addEventListener('load', later, { once: true });
}

/**
 * Runs the listener when a newer build has taken control of this window (not on the first
 * install, which only makes the current build available offline).
 */
export function onNewVersion(listener) {
	if (!supported) return () => {};
	listeners.add(listener);
	return () => listeners.delete(listener);
}
if (supported)
	navigator.serviceWorker.addEventListener('controllerchange', () => {
		if (!hadController) {
			hadController = true;
			return;
		}
		for (const listener of listeners) listener();
	});

/**
 * Asks the browser for a newer sw.js right now. Resolves to true when a new build was found (it
 * installs and the onNewVersion listeners fire shortly after), false when this build is current.
 */
export async function checkForUpdates() {
	const reg = await registerWorker();
	if (!reg) return false;
	await reg.update();
	return !!(reg.installing || reg.waiting);
}
