/**
 * The suite's entry point. On the root page it asks what to open before anything else loads:
 * the workspace shell stays hidden and the suite module (editors, storage, Teams) is fetched
 * only once the suite is picked. Product pages and links into a file load the suite at once.
 */
import { installSuiteErrorReporting, reportSuiteError } from './errors.js';
import { needsChooser, showChooser, workspaceStyles } from './start.js';
import { importExtensions } from './convert-import-types.js';
import { onNewVersion, scheduleWorker } from './updates.js';

// The site's Content Security Policy never allows `eval`. Zod (in the lazily loaded assistant and
// automation chunks) probes for it with `Function('')` when it builds its first object schema,
// which the browser reports as a violation; with its JIT off it skips the probe and validates the
// same way. Set before any chunk that loads Zod.
(globalThis.__zod_globalConfig ??= {}).jitless = true;

// The service worker registers a few seconds after the page has loaded (updates.js);
// it is told then which files the page loaded, so keep every entry. While the chooser is up
// nothing can be lost, so a newer build simply reloads into itself; once the workspace is open,
// pwa.js offers the reload.
if (/^https?:$/.test(location.protocol)) {
	performance.setResourceTimingBufferSize?.(4000);
	scheduleWorker();
	onNewVersion(() => {
		if ('start' in document.body.dataset) location.reload();
	});
}

installSuiteErrorReporting();
document.getElementById('file-input').accept += ',' + importExtensions.join(',');

function loadMain() {
	void workspaceStyles();
	return import('./main.js').catch((error) => {
		delete document.documentElement.dataset.boot;
		reportSuiteError(error, 'OOXML Office could not start. Reload the app to try again.');
	});
}

if (needsChooser()) {
	document.body.dataset.start = '';
	showChooser({
		required: true,
		onSuite: () => {
			document.documentElement.dataset.boot = 'pending';
			delete document.body.dataset.start;
			void loadMain();
		},
	});
	delete document.documentElement.dataset.boot;
} else void loadMain();
