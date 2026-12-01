import { chromium, defineConfig } from '@playwright/test';
import { resolveChromiumExecutable } from '../../scripts/ci/playwright-chromium.mjs';
import { browserPerformance } from '../../scripts/perf/browser-performance.mjs';

const port = Number(process.env.PLAYWRIGHT_PORT ?? 4180);
const origin = `http://127.0.0.1:${port}`;
const executablePath = resolveChromiumExecutable(chromium.executablePath());

export default defineConfig({
	testDir: '../../e2e/xlsx',
	fullyParallel: false,
	// CI's runners have 4 vCPUs: two workers about halve the suite and stay green, while four
	// saturate the CPU and the chart raster specs, which loop over dozens of fixtures, time out.
	workers: browserPerformance().workers,
	use: {
		// `vite preview` gzips every response on the fly (about 0.2 s for a 10 MB bundle), and each
		// test's fresh context downloads the whole demo again; on localhost that only burns the
		// runner's CPU, so ask for uncompressed responses.
		extraHTTPHeaders: { 'Accept-Encoding': 'identity' },
		baseURL: origin,
		headless: true,
		...(executablePath ? { launchOptions: { executablePath } } : {}),
	},
	webServer: {
		// Test the production build: the dev server issues hundreds of unbundled module requests per
		// page, which exhausts ephemeral ports on Windows (net::ERR_ADDRESS_IN_USE) over a full run.
		command: `bun run build && bun x vite preview ../../demos/xlsx/demo-vanilla --config vite.config.ts --host 127.0.0.1 --port ${port} --strictPort`,
		url: origin,
		reuseExistingServer: !process.env.CI,
		timeout: 180_000,
	},
	reporter: 'list',
});
