import { testVbaWorker } from '../../vba/__fixtures__/worker';
import { onTestFinished, expect } from 'vitest';
import JSZip from 'jszip';
import { EditorState } from 'prosemirror-state';
import { history } from 'prosemirror-history';
import { EditorView } from 'prosemirror-view';
import { loadDocx } from 'ooxml-core/docx';
import { VbaRunner, VbaHostObjects, basicVbaModule } from 'ooxml-core/vba/run';
import { modelToDoc, docToModel } from '../model-adapter';
import type { EditorCore } from '../editor-core';
import { documentVbaHost } from '../vba-host';

export const mark = '\r\u0007';
export const original = 'A' + mark + 'B' + mark + mark + 'C' + mark + 'D' + mark + mark + '\r';
export async function setup(mode = 'plain') {
	const zip = new JSZip();
	const p = (text: string) => '<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>' + text + '</w:t></w:r></w:p>';
	const cell = (text: string) => '<w:tc>' + p(text) + '</w:tc>';
	const merge = (text: string, type: string) =>
		'<w:tc><w:tcPr><w:vMerge w:val="' + type + '"/></w:tcPr>' + p(text) + '</w:tc>';
	const table = (firstRow: string) =>
		'<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2500"/><w:gridCol w:w="2500"/></w:tblGrid>' +
		'<w:tr>' +
		firstRow +
		'</w:tr><w:tr>' +
		(mode === 'hidden'
			? merge('Secret', 'continue')
			: mode === 'vertical'
				? merge('', 'continue')
				: cell('C')) +
		(mode === 'trailing' ? merge('', 'continue') : cell('D')) +
		'</w:tr></w:tbl>';
	const cases: Record<string, string> = {
		vertical: merge('A', 'restart') + cell('B'),
		hidden: merge('A', 'restart') + cell('B'),
		trailing: cell('A') + merge('B', 'restart'),
		gap: cell('A'),
		merge: '<w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr>' + p('A') + '</w:tc>',
		nested: '<w:tc>' + p('A') + table(cell('I') + cell('J')) + p('K') + '</w:tc>' + cell('B'),
		multi: '<w:tc>' + p('A') + p('X') + '</w:tc>' + cell('B'),
		control:
			'<w:sdt><w:sdtPr><w:id w:val="71"/><w:lock w:val="sdtContentLocked"/></w:sdtPr><w:sdtContent>' +
			cell('A') +
			'</w:sdtContent></w:sdt>' +
			cell('B'),
	};
	const first = cases[mode] ?? cell('A') + cell('B');
	zip.file(
		'word/document.xml',
		'<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>' +
			(mode === 'surrounded' ? p('Before') : '') +
			table(first) +
			(mode === 'two' ? table(cell('E') + cell('F')) : '') +
			(mode === 'surrounded' ? p('After') : '') +
			'<w:sectPr/></w:body></w:document>',
	);
	const loaded = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const doc = modelToDoc(loaded.model);
	const view = new EditorView(document.body, {
		state: EditorState.create({ doc, plugins: [history()] }),
		handleScrollToSelection: () => true,
	});
	onTestFinished(() => {
		view.destroy();
		document.body.replaceChildren();
	});
	const core = {
		view,
		model:
			mode === 'protected' ? { ...loaded.model, protection: { enforced: true } } : loaded.model,
		shell: {},
		canEditBody: () => mode !== 'readonly',
		targetView: () => view,
		collab: { active: mode === 'collab' },
		recordsChanges: () => mode === 'tracked',
		loadGeneration: 1,
	} as unknown as EditorCore;
	const run = async (body: string, dialect: 'word' | 'writer' = 'word') => {
		const objects = new VbaHostObjects();
		const host = documentVbaHost(core, undefined, dialect)(objects);
		const lines: string[] = [];
		const runner = new VbaRunner({
			objects,
			debug: (line) => lines.push(line.trim()),
			start: testVbaWorker,
		});
		try {
			const source = 'Sub Main()\n' + body + '\nEnd Sub';
			const module =
				dialect === 'writer'
					? basicVbaModule('Test', 'Option VBASupport 1\n' + source)
					: { kind: 'standard' as const, name: 'Test', source };
			expect((await runner.load({ ...host, modules: [module] })).diagnostics).toEqual([]);
			return { result: await runner.run('Test.Main'), lines };
		} finally {
			runner.dispose();
		}
	};
	const save = () => loaded.save(docToModel(view.state.doc, loaded.model, doc));
	return { view, doc, run, save };
}
