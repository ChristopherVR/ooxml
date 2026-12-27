// Two documents whose notes, comments, lists, styles and bookmarks have the same ids and names and
// other contents, for the tests that copy text from one into the other.
import type { Block, DocumentModel } from 'ooxml-core/docx';
import { TextSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import {
	externalRel,
	imageRel,
	NS,
	noisePng,
	packageOf,
	paragraph,
	pictureRun,
	relationship,
	textRun,
} from './picture-stories';

const run = (text: string, properties: string) =>
	`<w:r><w:rPr>${properties}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
const styled = (content: string, properties: string) =>
	`<w:p><w:pPr>${properties}</w:pPr>${content}</w:p>`;
const noteRef = (id: number, kind = 'footnote') =>
	`<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:${kind}Reference w:id="${id}"/></w:r>`;
const note = (id: number, content: string, kind = 'footnote') =>
	`<w:${kind} w:id="${id}"><w:p><w:r><w:${kind}Ref/></w:r>${content}</w:p></w:${kind}>`;
const notesPart = (kind: string, notes: string) => `<w:${kind}s ${NS}>${notes}</w:${kind}s>`;
const commented = (content: string, ids: number[]) =>
	ids.map((id) => `<w:commentRangeStart w:id="${id}"/>`).join('') +
	content +
	ids
		.map(
			(id) => `<w:commentRangeEnd w:id="${id}"/><w:r><w:commentReference w:id="${id}"/></w:r>`,
		)
		.join('');
const comment = (id: number, author: string, text: string) =>
	`<w:comment w:id="${id}" w:author="${author}" w:initials="${author[0]}" w:date="2024-01-02T03:04:05Z">${paragraph(textRun(text))}</w:comment>`;
const bookmark = (content: string) =>
	`<w:bookmarkStart w:id="5" w:name="Here"/>${content}<w:bookmarkEnd w:id="5"/>`;
const style = (id: string, name: string, properties: string, type = 'paragraph') =>
	`<w:style w:type="${type}" w:styleId="${id}"><w:name w:val="${name}"/>${properties}</w:style>`;
const heading = (color: string) =>
	style('Heading1', 'heading 1', `<w:rPr><w:b/><w:color w:val="${color}"/></w:rPr>`);
const stylesPart = (styles: string) =>
	`<w:styles ${NS}><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>${styles}</w:styles>`;
const numberingPart = (format: string, text: string) =>
	`<w:numbering ${NS}><w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="${format}"/><w:lvlText w:val="${text}"/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num></w:numbering>`;
const item = (text: string) =>
	styled(textRun(text), '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>');
const part = (name: string) => relationship(`rId_${name}`, name, `${name}.xml`);

/** What the note of the source shows its picture from. */
export const NOTE_PICTURE = noisePng(16, 8, 7);

export const sourcePackage = () =>
	packageOf({
		body:
			paragraph(
				`${textRun('First')}${noteRef(1)}${textRun(' second')}${noteRef(2)}${textRun(' third')}${noteRef(1, 'endnote')}${textRun(' done.')}`,
			) +
			styled(textRun('Called out'), '<w:pStyle w:val="Callout"/><w:jc w:val="center"/>') +
			styled(textRun('A heading'), '<w:pStyle w:val="Heading1"/>') +
			item('item one') +
			item('item two') +
			paragraph(`${textRun('Pre ')}${commented(textRun('commented'), [0, 1])}${textRun(' post')}`) +
			paragraph(`${textRun('Mark ')}${bookmark(textRun('marked'))}${textRun(' over')}`) +
			paragraph(
				`${textRun('Tracked ')}<w:ins w:id="7" w:author="Rev" w:date="2024-01-02T03:04:05Z">${textRun('added')}</w:ins><w:del w:id="8" w:author="Rev" w:date="2024-01-02T03:04:05Z"><w:r><w:delText>removed</w:delText></w:r></w:del>${textRun(' tail')}`,
			) +
			`<w:sdt><w:sdtPr><w:alias w:val="Block"/><w:id w:val="777"/></w:sdtPr><w:sdtContent>${paragraph(textRun('Controlled'))}</w:sdtContent></w:sdt>` +
			paragraph(textRun('Source end')),
		bodyRels: ['footnotes', 'endnotes', 'comments', 'styles', 'numbering'].map(part).join(''),
		parts: {
			'word/footnotes.xml': notesPart(
				'footnote',
				note(1, textRun('source one')) +
					note(
						2,
						`${textRun('source two ')}${run('bold', '<w:b/>')}<w:hyperlink r:id="rIdL">${textRun('link')}</w:hyperlink>${pictureRun({ id: 9 })}`,
					),
			),
			'word/_rels/footnotes.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${imageRel('rId1', 'media/note.png')}${externalRel('rIdL', 'hyperlink', 'https://example.com/note')}</Relationships>`,
			'word/media/note.png': NOTE_PICTURE,
			'word/endnotes.xml': notesPart('endnote', note(1, textRun('source end'), 'endnote')),
			'word/comments.xml': `<w:comments ${NS}>${comment(0, 'Ann', 'source comment')}${comment(1, 'Zed', 'second')}</w:comments>`,
			'word/styles.xml': stylesPart(
				heading('FF0000') +
					style('Base', 'Base Style', '<w:rPr><w:i/></w:rPr>') +
					style(
						'Callout',
						'Callout',
						'<w:basedOn w:val="Base"/><w:pPr><w:ind w:left="720"/></w:pPr>',
					),
			),
			'word/numbering.xml': numberingPart('upperLetter', '%1)'),
		},
	});

export const targetPackage = () =>
	packageOf({
		body:
			paragraph(
				`${textRun('Target')}${noteRef(1)}${textRun(' two')}${noteRef(2)}${textRun(' end.')}`,
			) +
			item('target item') +
			paragraph(commented(textRun('Target commented'), [0])) +
			paragraph(textRun('Target end')) +
			'<w:sectPr><w:headerReference w:type="default" r:id="rId_header"/></w:sectPr>',
		bodyRels:
			['footnotes', 'comments', 'styles', 'numbering'].map(part).join('') +
			relationship('rId_header', 'header', 'header1.xml'),
		parts: {
			'word/header1.xml': `<w:hdr ${NS}>${paragraph(textRun('Header'))}</w:hdr>`,
			'word/footnotes.xml': notesPart(
				'footnote',
				note(1, textRun('target one')) + note(2, textRun('target two')),
			),
			'word/comments.xml': `<w:comments ${NS}>${comment(0, 'Bob', 'target comment')}</w:comments>`,
			'word/styles.xml': stylesPart(heading('0000FF')),
			'word/numbering.xml': numberingPart('decimal', '%1.'),
		},
	});

/** Where `text` starts in the document of `view`. */
export function placeOf(view: EditorView, text: string): number {
	let at = -1;
	view.state.doc.descendants((node, pos) => {
		if (at < 0 && node.isText && node.text!.includes(text)) at = pos + node.text!.indexOf(text);
	});
	if (at < 0) throw new Error(`no ${text}`);
	return at;
}
const select = (view: EditorView, from: number, to = from) =>
	view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, from, to)));

/** The clipboard's HTML for a copy of the text from the start of `first` to the end of `last`. */
export function copyText(view: EditorView, first: string, last = first, cut = false): string {
	select(view, placeOf(view, first), placeOf(view, last) + last.length);
	const { dom } = view.serializeForClipboard(view.state.selection.content());
	if (cut) view.dispatch(view.state.tr.deleteSelection().setMeta('uiEvent', 'cut'));
	return dom.innerHTML;
}
/** Pastes `html` behind `text`. */
export function pasteAfter(view: EditorView, text: string, html: string): void {
	select(view, placeOf(view, text) + text.length);
	view.pasteHTML(html);
}

/** The text of `blocks`, those of tables included, with each picture as `[picture]`. */
export const blocksText = (blocks: readonly Block[] | undefined): string =>
	(blocks ?? [])
		.map((block) =>
			'runs' in block
				? block.runs.map((each) => (each.image ? '[picture]' : each.text)).join('')
				: '[table]',
		)
		.join('|');
/** The text of each note that a reference of `blocks` shows, in their order. */
export function notesShown(model: DocumentModel): string[] {
	const shown: string[] = [];
	for (const block of model.blocks)
		if ('runs' in block)
			for (const { noteReference: reference } of block.runs)
				if (reference) {
					const found = model[`${reference.kind}s`]?.filter(({ id }) => id === reference.id);
					shown.push(found?.length === 1 ? blocksText(found[0]!.blocks).trim() : 'none');
				}
	return shown;
}
