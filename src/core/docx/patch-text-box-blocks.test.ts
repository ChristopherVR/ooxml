import { describe, expect, it } from 'vitest';
import { NS } from '../xml/index';
import { hasUnmatchedTextBoxFallback } from './patch-text-box-blocks';
import { parseXml } from './xml';

const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';

const story = (id: number, text: string, paraId: string) =>
	`<w:txbxContent><w:p w14:paraId="${paraId}" w14:textId="${paraId}"><w:bookmarkStart w:id="${id}" w:name="_Hlk1"/><w:r><w:t>${text}</w:t></w:r><w:bookmarkEnd w:id="${id}"/></w:p></w:txbxContent>`;

/** A part holding one Word-style text box: a `wps` Choice and a VML Fallback with their stories. */
const part = (choice: string, fallback: string) =>
	parseXml(
		`<w:document xmlns:w="${NS.w}" xmlns:w14="${W14}" xmlns:mc="${MC}" xmlns:wps="${WPS}" xmlns:v="urn:schemas-microsoft-com:vml"><w:body><w:p><w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wps:wsp><wps:txbx>${choice}</wps:txbx></wps:wsp></w:drawing></mc:Choice><mc:Fallback><w:pict><v:shape><v:textbox>${fallback}</v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent></w:r></w:p></w:body></w:document>`,
	);

describe('hasUnmatchedTextBoxFallback', () => {
	it('matches a fallback that differs only in bookmark and paragraph ids', () => {
		expect(
			hasUnmatchedTextBoxFallback(part(story(0, 'Same', '1A2B3C4D'), story(7, 'Same', '5E6F7A8B'))),
		).toBe(false);
	});

	it('matches an identical fallback', () => {
		const same = story(0, 'Same', '1A2B3C4D');
		expect(hasUnmatchedTextBoxFallback(part(same, same))).toBe(false);
	});

	it('reports a fallback whose story holds different text', () => {
		expect(
			hasUnmatchedTextBoxFallback(
				part(story(0, 'Same', '1A2B3C4D'), story(0, 'Other', '1A2B3C4D')),
			),
		).toBe(true);
	});

	it('reports a fallback whose bookmarks pair differently', () => {
		const choice = `<w:txbxContent><w:p><w:bookmarkStart w:id="0" w:name="a"/><w:bookmarkStart w:id="1" w:name="b"/><w:r><w:t>Same</w:t></w:r><w:bookmarkEnd w:id="0"/><w:bookmarkEnd w:id="1"/></w:p></w:txbxContent>`;
		const fallback = `<w:txbxContent><w:p><w:bookmarkStart w:id="5" w:name="a"/><w:bookmarkStart w:id="6" w:name="b"/><w:r><w:t>Same</w:t></w:r><w:bookmarkEnd w:id="6"/><w:bookmarkEnd w:id="5"/></w:p></w:txbxContent>`;
		expect(hasUnmatchedTextBoxFallback(part(choice, fallback))).toBe(true);
	});
});
