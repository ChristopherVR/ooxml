import JSZip from 'jszip';
import { buildBasicPackage } from './basic-package';

/** Generated text-only Impress deck. The Basic entries have no event bindings. */
export async function buildBasicPresentation() {
	const zip = new JSZip();
	const mime = 'application/vnd.oasis.opendocument.presentation';
	zip.file('mimetype', mime, { compression: 'STORE' });
	zip.file(
		'content.xml',
		`<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" office:version="1.3">
<office:body><office:presentation>
<draw:page draw:name="Intro">
<draw:frame draw:name="Title" svg:x="1in" svg:y="1in" svg:width="6in" svg:height="1in"><draw:text-box><text:p>Hello</text:p></draw:text-box></draw:frame>
<draw:frame draw:name="Subtitle" svg:x="1in" svg:y="2in" svg:width="6in" svg:height="2in"><draw:text-box><text:p>First<text:s/><text:span>line</text:span></text:p><text:p>Second line</text:p></draw:text-box></draw:frame>
</draw:page>
<draw:page draw:name="Summary">
<draw:frame draw:name="Title" svg:x="1in" svg:y="1in" svg:width="6in" svg:height="1in"><draw:text-box><text:p>Done</text:p></draw:text-box></draw:frame>
</draw:page>
</office:presentation></office:body></office:document-content>`,
	);
	zip.file(
		'META-INF/manifest.xml',
		`<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3">
<manifest:file-entry manifest:full-path="/" manifest:media-type="${mime}"/>
<manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>
</manifest:manifest>`,
	);
	return buildBasicPackage(
		'presentation',
		{
			Standard: {
				Entry: `REM  *****  BASIC  *****
Public Sub Greet()
Dim title As Object, cursor As Object
title = ThisComponent.DrawPages.getByName("Intro").getByIndex(0)
title.String = "Hello Impress"
cursor = title.createTextCursor()
cursor.gotoEnd False
cursor.goLeft 7, True
cursor.CharFontName = "Georgia"
cursor.CharHeight = 24
cursor.CharWeight = com.sun.star.awt.FontWeight.BOLD
End Sub`,
			},
			Reports: {
				Helpers: `Option VBASupport 1
Public Sub Finish()
ThisComponent.DrawPages.getByIndex(1).getByIndex(0).String = "Finished"
End Sub`,
			},
		},
		await zip.generateAsync({ type: 'uint8array' }),
	);
}
