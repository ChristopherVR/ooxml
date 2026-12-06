import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join } from 'node:path';
import { test } from 'node:test';
import { fileURLToPath } from 'node:url';
import { findRawZipOpens } from './check-zip-open.mjs';

const SCRIPT = fileURLToPath(new URL('./check-zip-open.mjs', import.meta.url));
const RAW = 'export const open = (bytes) => JSZip.loadAsync(bytes);\n';

function fixture(t, files) {
	const root = mkdtempSync(join(tmpdir(), 'ooxml-zip-open-'));
	// The target is the unique temporary directory created above.
	t.after(() => rmSync(root, { recursive: true, force: true }));
	for (const [name, source] of Object.entries(files)) {
		mkdirSync(dirname(join(root, name)), { recursive: true });
		writeFileSync(join(root, name), source);
	}
	return root;
}

test('reports a raw open in shipped source of every root', (t) => {
	const root = fixture(t, {
		'src/core/pptx/load.ts': `\n${RAW}`,
		'src/ui/src/open.ts': RAW,
		'viewers/office-suite/src/open.js': RAW,
		'mcp/src/open.js': RAW,
		'viewers/docx/packages/react/src/open.tsx': RAW,
	});
	assert.deepEqual(findRawZipOpens(root).sort(), [
		'mcp/src/open.js:1',
		'src/core/pptx/load.ts:2',
		'src/ui/src/open.ts:1',
		'viewers/docx/packages/react/src/open.tsx:1',
		'viewers/office-suite/src/open.js:1',
	]);
});

test('allows the guard itself, tests, fixtures and scripts', (t) => {
	const root = fixture(t, {
		'src/core/opc/zip-limits.ts': RAW,
		'src/core/opc/a.test.ts': RAW,
		'src/core/docx/test-support/inspect.ts': RAW,
		'src/core/pptx/__tests__/helpers/deck.ts': RAW,
		'src/core/pptx/core/deck.test-util.ts': RAW,
		'src/core/xlsx/write/mini-package-fixtures.ts': RAW,
		'src/core/scripts/build.ts': RAW,
		'viewers/pptx/scripts/make.mjs': RAW,
		'src/core/node_modules/jszip/index.js': RAW,
	});
	assert.deepEqual(findRawZipOpens(root), []);
});

test('in a git work tree, skips what git ignores and still reads untracked source', (t) => {
	const root = fixture(t, {
		'.gitignore': 'site-dist/\n.browser-test-dist/\n',
		'viewers/visio/site-dist/assets/demo.js': RAW,
		'viewers/visio/.browser-test-dist/demo-react/index.js': RAW,
		'viewers/visio/src/new-reader.ts': RAW,
	});
	spawnSync('git', ['init', '-q'], { cwd: root });
	assert.deepEqual(findRawZipOpens(root), ['viewers/visio/src/new-reader.ts:1']);
});

test('skips temporary core build configs while still scanning their sources', (t) => {
	const root = fixture(t, {
		'src/core/tsup.config.bundled_ckon15vszq.mjs': RAW,
		'src/core/tsup.pptx-editor.config.bundled_ckon15vszq.mjs': RAW,
		'src/core/tsup.config.ts': RAW,
	});
	assert.deepEqual(findRawZipOpens(root), ['src/core/tsup.config.ts:1']);
});

test('reports opens the file layout or spelling would otherwise hide', (t) => {
	const computed = "import JSZip from 'jszip';\nconst open = name();\nJSZip[open](b);\n";
	const root = fixture(t, {
		'src/core/opc/fixture-reader.ts': RAW,
		'src/core/docs/open.ts': RAW,
		'src/core/xlsx/test/open.ts': RAW,
		'src/ui/src/scripts/open.ts': RAW,
		'viewers/docx/packages/react/src/docs/open.ts': RAW,
		'demos/docx/src/open.ts': RAW,
		'site/docs/open.js': RAW,
		'viewers/office-suite/src/computed.js': computed,
		'viewers/office-suite/src/instance.js':
			"import Zip from 'jszip';\nconst zip = new Zip();\nzip[name](bytes);\n",
		'viewers/office-suite/src/alias.js':
			"const Z = (await import('jszip')).default;\nconst A = Z;\nReflect.get(A, name);\n",
		'mcp/src/split.js': "const name = 'load' + 'Async';\n",
	});
	assert.deepEqual(findRawZipOpens(root).sort(), [
		'demos/docx/src/open.ts:1',
		'mcp/src/split.js:1',
		'site/docs/open.js:1',
		'src/core/docs/open.ts:1',
		'src/core/opc/fixture-reader.ts:1',
		'src/core/xlsx/test/open.ts:1',
		'src/ui/src/scripts/open.ts:1',
		'viewers/docx/packages/react/src/docs/open.ts:1',
		'viewers/office-suite/src/alias.js:3',
		'viewers/office-suite/src/computed.js:3',
		'viewers/office-suite/src/instance.js:3',
	]);
});

test('leaves ordinary zip writing alone', (t) => {
	const root = fixture(t, {
		'src/core/write.ts':
			"import JSZip from 'jszip';\nconst zip = new JSZip();\nzip.file('a', 'b');\nconst parts = [zip];\nparts[0];\n",
		'src/core/types.ts': "import type JSZip from 'jszip';\nexport type Z = JSZip;\n",
	});
	assert.deepEqual(findRawZipOpens(root), []);
});

test('the command fails on a raw open and names it', (t) => {
	const root = fixture(t, { 'src/core/load.ts': RAW });
	const result = spawnSync(process.execPath, [SCRIPT, root], { encoding: 'utf8' });
	assert.equal(result.status, 1);
	assert.match(result.stderr, /src\/core\/load\.ts:1/);
});

test('this repository has no raw open', () => {
	assert.deepEqual(findRawZipOpens(), []);
});
