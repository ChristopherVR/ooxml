import { runNpm } from './npm-command.mjs';
import { execFileSync } from 'node:child_process';
import { mkdtempSync, writeFileSync, readdirSync, readFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { resolve, dirname } from 'node:path';
import { fileURLToPath } from 'node:url';
import assert from 'node:assert/strict';

const root = resolve(dirname(fileURLToPath(import.meta.url)), '..'),
	temporary = mkdtempSync(resolve(tmpdir(), 'visio-packed-consumer-'));
const env = {
	...process.env,
	npm_config_cache: resolve(temporary, 'npm-cache'),
};
const run = (command, args, cwd = temporary) =>
	execFileSync(command, args, { cwd, env, stdio: 'inherit' });
const packed = JSON.parse(
	runNpm(['pack', '--json', '--ignore-scripts', '--pack-destination', temporary], {
		cwd: root,
		env,
		encoding: 'utf8',
	}),
)[0];
// The viewer, its renderer and both workers ship in ooxml-ui/visio; this package re-exports them.
assert.ok(
	!packed.files.some((file) => /^dist\/assets\/(?:parse|edit)-worker-/.test(file.path)),
	'The workers must come from ooxml-ui, not be bundled again',
);
assert.ok(
	!packed.files.some((file) => /\.test\.|test-fixture|integration\//.test(file.path)),
	'Fixtures and development patches must not ship in the package',
);
writeFileSync(
	resolve(temporary, 'package.json'),
	JSON.stringify({
		name: 'visio-packed-consumer',
		version: '0.0.0',
		private: true,
		type: 'module',
		dependencies: {
			'ooxml-core': JSON.parse(readFileSync(resolve(root, 'package.json'), 'utf8')).dependencies[
				'ooxml-core'
			],
			'ooxml-ui': JSON.parse(readFileSync(resolve(root, 'package.json'), 'utf8')).dependencies[
				'ooxml-ui'
			],
			'@christophervr/visio-viewer': `file:${resolve(temporary, packed.filename)}`,
		},
	}),
);
runNpm(['install', '--ignore-scripts'], { cwd: temporary, env, stdio: 'inherit' });
run(process.execPath, [
	'--input-type=module',
	'-e',
	`const m=await import('@christophervr/visio-viewer');if(!m.ViewerController||!m.registerVisioViewer||!m.exportPageSvg||m.MAX_SVG_EXPORT_BYTES!==16777216||m.TEXT_SEARCH_LIMITS.queryCharacters!==256||!m.createPrintSnapshot||m.PRINT_SNAPSHOT_LIMITS.maxPages!==32||m.VIEWER_LAYER_LIMITS.controls!==200)throw Error('Missing public API');`,
]);
writeFileSync(
	resolve(temporary, 'smoke.ts'),
	`import { ViewerController, exportPageSvg, type SvgExportOptions, type SvgExportResult, type MountedViewer, type ViewerOptions, type TextSearchState, type PrintSnapshot, type CurrentPagePrintSnapshotOptions, type LayerVisibilityOverride, type ViewerEditState, type VsdxExportResult } from '@christophervr/visio-viewer'; const controller=new ViewerController(); const props:ViewerOptions={zoom:1}; controller.setZoom(props.zoom!); controller.setSearchQuery("literal text"); controller.nextSearchResult(); const search:TextSearchState=controller.state.search; void search; const exportOptions:SvgExportOptions={maxBytes:100000}; const exporter:(...args:Parameters<typeof exportPageSvg>)=>SvgExportResult=exportPageSvg; function snapshot(viewer:MountedViewer):SvgExportResult { return viewer.exportSvg(exportOptions); } const printOptions:CurrentPagePrintSnapshotOptions={limits:{maxPages:1}}; function prepare(viewer:MountedViewer):PrintSnapshot { return viewer.createPrintSnapshot(printOptions); } function layers(viewer:MountedViewer):void { viewer.setLayerVisibility("0","1",false); viewer.setLayerVisibility("0","1",null); viewer.resetLayerVisibility("0"); viewer.resetLayerVisibility(); } const overrides:readonly LayerVisibilityOverride[]=controller.state.layerVisibilityOverrides; void overrides; void layers; void exporter; void snapshot; void prepare; const editState:ViewerEditState=controller.state.edit; const saved:VsdxExportResult=controller.exportVsdx(); const edit:Promise<void>=controller.replacePlainText('1','1','literal'); const undo:Promise<void>=controller.undo(); const redo:Promise<void>=controller.redo(); controller.cancelEdit(); function mountedEdit(viewer:MountedViewer):VsdxExportResult { void viewer.replacePlainText('1','1','literal'); void viewer.undo(); void viewer.redo(); viewer.cancelEdit(); return viewer.exportVsdx(); } void editState; void saved; void edit; void undo; void redo; void mountedEdit;`,
);
run(process.execPath, [
	resolve(root, 'node_modules/typescript/bin/tsc'),
	'--noEmit',
	'--module',
	'nodenext',
	'--target',
	'es2022',
	'--lib',
	'es2022,dom',
	'--skipLibCheck',
	'smoke.ts',
]);
writeFileSync(
	resolve(temporary, 'index.html'),
	'<div id="app"></div><script type="module" src="./main.js"></script>',
);
writeFileSync(
	resolve(temporary, 'main.js'),
	`import { registerVisioViewer } from '@christophervr/visio-viewer'; registerVisioViewer();document.getElementById('app').append(document.createElement('visio-viewer'));`,
);
writeFileSync(
	resolve(temporary, 'vite.config.mjs'),
	`export default {base:'./',build:{outDir:'build'}};`,
);
run(process.execPath, [resolve(root, 'node_modules/vite/bin/vite.js'), 'build']);
assert.ok(
	readdirSync(resolve(temporary, 'build/assets')).some((file) =>
		/^parse-worker-.*\.js$/.test(file),
	),
	'Consumer build must resolve the packaged worker',
);
// Since ooxml-ui 2.9.1 the parse worker serves edits through a dynamic import, which the consumer's
// bundler may inline into the parse worker chunk; older releases ship a separate edit worker.
const consumerAssets = readdirSync(resolve(temporary, 'build/assets'));
assert.ok(
	consumerAssets.some((file) => /^edit-worker-.*\.js$/.test(file)) ||
		consumerAssets.some(
			(file) =>
				/^parse-worker-.*\.js$/.test(file) &&
				readFileSync(resolve(temporary, 'build/assets', file), 'utf8').includes(
					'replace-plain-text',
				),
		),
	'Consumer build must resolve the packaged edit worker',
);
run(process.execPath, [
	resolve(root, 'scripts/test-worker-bundle.mjs'),
	resolve(temporary, 'build/assets'),
	'--registry-runtime',
]);
console.log(`Packed ESM/type declarations/consumer build/worker checks passed: ${temporary}`);
