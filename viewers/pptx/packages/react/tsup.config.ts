import { defineConfig } from 'tsup';

import { coreAsOoxmlCoreEsbuild } from '../../scripts/core-as-ooxml-core.mjs';
import pkg from './package.json' with { type: 'json' };

export default defineConfig((options) => ({
	entry: [
		'src/index.ts',
		'src/no-i18next.ts',
		'src/viewer/index.ts',
		'src/i18n.ts',
		'src/internals.ts',
		'src/ai.ts',
	],
	format: ['esm', 'cjs'],
	minify: false,
	// File > Account's About panel reads this to show the installed package
	// version without bundling `package.json` itself.
	define: {
		__PPTX_PACKAGE_VERSION__: JSON.stringify(pkg.version),
	},
	// Inline the .d.ts of the bundled internal workspace packages so the
	// published types resolve standalone: consumers don't need (and for
	// `pptx-viewer-shared`, can't get) those packages from npm. Mirrors the
	// runtime `noExternal` below and the Vue package's dts `bundledPackages`.
	dts: false,
	splitting: true,
	sourcemap: false,
	clean: !options.watch,
	// `ooxml-ui` depends on `ooxml-core`, so inlining the core here as well would ship it twice.
	external: [
		/^ooxml-ui(?:\/|$)/,
		/^ooxml-core(?:\/|$)/,
		'react',
		'react-dom',
		'framer-motion',
		'lucide-react',
		'react-icons',
		'html2canvas-pro',
		'jspdf',
		'jszip',
		'fast-xml-parser',
		'clsx',
		'tailwind-merge',
		'i18next',
		'react-i18next',
		// Shared types inserted into a host-owned Y.Doc must use its Yjs runtime.
		'yjs',
		// Optional AI SDK peers, reachable only through the lazily-loaded AI
		// chat panel / `pptx-viewer-shared/ai` subpath. Kept external so the
		// dynamic `import('ai')` inside shared stays a real optional runtime
		// import and neither SDK is ever inlined into this bundle.
		'ai',
		'@ai-sdk/react',
		// Node-only canvas backend the core `.ppt` writer loads to rasterise an
		// SVG outside a browser; optional peer, never part of a browser bundle.
		'@napi-rs/canvas',
	],
	// The internal workspace package `pptx-viewer-core` (a thin re-export of
	// `ooxml-core/pptx`) is resolved to `ooxml-core/pptx` itself, so consumers
	// can install just `pptx-react-viewer`. The core, and with it `emf-converter`
	// and `mtx-decompressor`, stays external above.
	esbuildPlugins: [coreAsOoxmlCoreEsbuild],
	treeshake: true,
	platform: 'browser',
}));
