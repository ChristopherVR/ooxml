import JSZip from 'jszip';
import { createDocument, saveDocx } from '../../../viewers/docx/packages/core/src/index';
import { createVbaProjectModel, saveVbaProject } from '../../../src/core/vba/write';
import { buildBasicPackage } from '../../../src/core/vba/test-support/basic-package';

/** Test-only documents. Both start with Hello and neither has event bindings. */
export async function macroDocument(writer: boolean) {
	if (!writer) {
		const doc = createDocument();
		doc.blocks = [{ type: 'paragraph', id: 'p1', runs: [{ text: 'Hello' }] }];
		const project = createVbaProjectModel('word');
		project.addModule('standard', {
			name: 'Greetings',
			code: `Public Sub StyleGreeting()
Dim r As Range
Set r = ActiveDocument.Range(0,5)
r.InsertAfter " Word"
r.ParagraphFormat.Alignment = wdAlignParagraphCenter
r.ParagraphFormat.SpaceBefore = 7.2
r.ParagraphFormat.SpaceAfter = 14.4
r.Select
Selection.Font.Name = "Georgia"
Selection.Font.Size = 18
Selection.Font.Bold = True
End Sub`,
		});
		return (await saveVbaProject(await saveDocx(doc), project)).bytes;
	}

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
				Entry: `Public Sub StyleGreeting()
Dim body As Object, cursor As Object
body = ThisComponent.Text
cursor = body.createTextCursor()
cursor.gotoEnd False
body.insertString cursor, " Writer", False
cursor.gotoStart False
cursor.gotoEnd True
cursor.ParaAdjust = com.sun.star.style.ParagraphAdjust.CENTER
cursor.ParaTopMargin = 254
cursor.ParaBottomMargin = 508
cursor.CharFontName = "Georgia"
cursor.CharHeight = 18
cursor.CharWeight = com.sun.star.awt.FontWeight.BOLD
End Sub`,
			},
			Reports: {
				Helpers: `Option VBASupport 1
Public Sub OtherGreeting()
ThisComponent.Text.String = "Unselected"
End Sub`,
			},
		},
		await zip.generateAsync({ type: 'uint8array' }),
	);
}
