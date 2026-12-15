import JSZip from 'jszip';
import type { BasicDocumentKind } from '../basic-source';

/** Generate just the two local library lists and their named module
 * records. A null source makes a deliberately malformed module part. */
export async function buildBasicPackage(
	kind: BasicDocumentKind,
	libraries: Readonly<Record<string, Readonly<Record<string, string | null>>>>,
	base?: Uint8Array,
) {
	const zip = base ? await JSZip.loadAsync(base) : new JSZip();
	const mime = 'application/vnd.oasis.opendocument.' + kind;
	const path = 'META-INF/manifest.xml';
	if (!base) {
		zip.file('mimetype', mime, { compression: 'STORE' });
		zip.file('content.xml', '<document/>');
		zip.file(
			path,
			`<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"><manifest:file-entry manifest:full-path="/" manifest:media-type="${mime}"/></manifest:manifest>`,
		);
	}
	const lib =
		'xmlns:library="http://openoffice.org/2000/library" xmlns:xlink="http://www.w3.org/1999/xlink"';
	const refs: string[] = [];
	const part = (partPath: string, body: string) => {
		zip.file(partPath, body, { createFolders: false });
		refs.push(
			`<manifest:file-entry manifest:full-path="${partPath}" manifest:media-type="text/xml"/>`,
		);
	};
	const catalog: string[] = [];
	for (const [library, modules] of Object.entries(libraries)) {
		const folder = 'Basic/' + library + '/';
		catalog.push(`<library:library library:name="${library}" library:link="false"/>`);
		const entries = Object.keys(modules).map((name) => `<library:element library:name="${name}"/>`);
		part(
			folder + 'script-lb.xml',
			`<library:library ${lib} library:name="${library}" library:readonly="false" library:passwordprotected="false">${entries.join('')}</library:library>`,
		);
		for (const [name, source] of Object.entries(modules)) {
			part(
				folder + name + '.xml',
				source === null
					? 'not a module'
					: `<script:module xmlns:script="http://openoffice.org/2000/script" script:name="${name}" script:language="StarBasic"><![CDATA[${source}]]></script:module>`,
			);
		}
	}
	part('Basic/script-lc.xml', `<library:libraries ${lib}>${catalog.join('')}</library:libraries>`);
	const manifest = await zip.file(path)!.async('string');
	zip.file(path, manifest.replace('</manifest:manifest>', refs.join('') + '</manifest:manifest>'));
	return zip.generateAsync({ type: 'uint8array' });
}

/** A real spreadsheet with no events. The two macros must be selected
 * and invoked explicitly through the test host's consent workflow. */
export async function buildBasicWorkbook(): Promise<Uint8Array> {
	const { createWorkbook } = await import('../../xlsx/workbook');
	const { saveOds } = await import('../../xlsx/ods/write');
	const base = await saveOds(createWorkbook({ sheets: ['Sheet1'] }));
	return buildBasicPackage(
		'spreadsheet',
		{
			Standard: {
				Entry: `REM  *****  BASIC  *****
Public Sub WriteName()
ThisComponent.Sheets.getByIndex(0).getCellRangeByName("B2").String = "Hello Calc"
End Sub`,
			},
			Reports: {
				Helpers: `Option VBASupport 1
Public Sub WriteFromVba()
ThisComponent.Sheets.getByIndex(0).getCellRangeByName("B2").String = "Hello VBA"
End Sub`,
			},
		},
		base,
	);
}

/** A packaged Writer document with a plain Basic cursor edit, a second
 * VBA-compatible entry point and no automatic event bindings. */
export async function buildBasicDocument(): Promise<Uint8Array> {
	const zip = new JSZip();
	const mime = 'application/vnd.oasis.opendocument.text';
	zip.file('mimetype', mime, { compression: 'STORE' });
	zip.file(
		'content.xml',
		`<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" office:version="1.3">
<office:body><office:text><text:p>Hello</text:p></office:text></office:body>
</office:document-content>`,
	);
	zip.file(
		'META-INF/manifest.xml',
		`<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3">
<manifest:file-entry manifest:full-path="/" manifest:media-type="${mime}"/>
<manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>
</manifest:manifest>`,
	);
	return buildBasicPackage(
		'text',
		{
			Standard: {
				Entry: `REM  *****  BASIC  *****
Public Sub Greet()
Dim body As Object, cursor As Object
body = ThisComponent.Text
cursor = body.createTextCursor()
cursor.gotoEnd False
body.insertString cursor, " Writer", False
End Sub`,
			},
			Reports: {
				Helpers: `Option VBASupport 1
Public Sub ReplaceGreeting()
ThisComponent.Text.String = "Hello VBA"
End Sub`,
			},
		},
		await zip.generateAsync({ type: 'uint8array' }),
	);
}
