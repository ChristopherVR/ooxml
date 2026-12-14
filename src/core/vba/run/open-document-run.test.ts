import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { readOpenDocumentBasicModule } from '../basic-source';
import { basicVbaModule } from './basic-module';
import { VbaHostObjects } from './host-objects';
import { impressVbaHost } from './impress-host';
import { VbaRunner } from './runner';
import { channel } from './test-channel';
import { writerVbaHost } from './writer-host';

async function fixture(kind: 'text' | 'presentation', code: string) {
	const zip = new JSZip();
	zip.file('mimetype', 'application/vnd.oasis.opendocument.' + kind, { compression: 'STORE' });
	zip.file(
		'content.xml',
		`<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"><office:body><office:${kind}/></office:body></office:document-content>`,
	);
	for (const [library, body] of [
		['Reports', code],
		['Standard', 'Sub Report()\nErr.Raise 5\nEnd Sub'],
	])
		zip.file(
			'Basic/' + library + '/Tools.xml',
			`<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE script:module PUBLIC "-//OpenOffice.org//DTD OfficeDocument 1.0//EN" "module.dtd">
<script:module xmlns:script="http://openoffice.org/2000/script" script:name="Tools" script:language="StarBasic" script:moduleType="normal"><![CDATA[Option VBASupport 1
Option Explicit
${body}
]]></script:module>`,
		);
	return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

describe('explicit OpenDocument Basic selection', () => {
	it('runs just the requested Writer module from an ODT against a supplied story with CRLF reads', async () => {
		const bytes = await fixture(
			'text',
			`Function Report() As String
Dim t As Object
Set t = ThisComponent.Text
t.insertString t.End, " & edited", False
Report = t.String
End Function`,
		);
		let story = 'First\rLast\r';
		const objects = new VbaHostObjects();
		const host = writerVbaHost({
			name: () => 'Notes.odt',
			lineEnding: '\r\n',
			text: () => story,
			replaceText: ({ start, end }, value) => {
				story = story.slice(0, start) + value + story.slice(end);
				return start + value.length;
			},
		})(objects);
		const runner = new VbaRunner({ objects, start: channel });
		try {
			const module = basicVbaModule(
				'Tools',
				await readOpenDocumentBasicModule(bytes, 'text', 'Tools', 'Reports'),
			);
			expect((await runner.load({ ...host, modules: [module] })).diagnostics).toEqual([]);
			expect(story).toBe('First\rLast\r');
			expect(await runner.run('Tools.Report')).toMatchObject({
				value: { t: 'string', v: 'First\r\nLast & edited' },
			});
			expect(story).toBe('First\rLast & edited\r');
		} finally {
			runner.dispose();
		}
	});
	it('runs the selected Impress module from an ODP against the active presentation port', async () => {
		const bytes = await fixture(
			'presentation',
			`Sub Report()
Dim page As Object
Set page = ThisComponent.DrawPages.getByIndex(0)
page.getByIndex(0).String = page.Name & " updated"
End Sub`,
		);
		const objects = new VbaHostObjects();
		let title = 'Draft';
		const host = impressVbaHost({
			name: () => 'Pitch.odp',
			writableText: true,
			pages: () => [
				{
					name: 'Overview',
					shapes: [
						{
							name: 'Heading',
							get text() {
								return title;
							},
							replaceText: (value) => {
								title = value;
							},
						},
					],
				},
			],
		})(objects);
		const runner = new VbaRunner({ objects, start: channel });
		try {
			await expect(
				readOpenDocumentBasicModule(bytes, 'text', 'Tools', 'Reports'),
			).rejects.toThrow();
			await expect(
				readOpenDocumentBasicModule(bytes, 'presentation', 'Tools', '../Reports'),
			).rejects.toThrow();
			await expect(
				readOpenDocumentBasicModule(bytes, 'presentation', 'Tools', 'Reports', {
					maxEntryBytes: 200,
				}),
			).rejects.toThrow();
			const module = basicVbaModule(
				'Tools',
				await readOpenDocumentBasicModule(bytes, 'presentation', 'Tools', 'Reports'),
			);
			expect((await runner.load({ ...host, modules: [module] })).diagnostics).toEqual([]);
			expect(title).toBe('Draft');
			expect(await runner.run('Tools.Report')).toMatchObject({ status: 'completed' });
			expect(title).toBe('Overview updated');
		} finally {
			runner.dispose();
		}
	});
});
