import { encodePng } from '../../drawingml/raster-encode';
import { relatedPackage, storyPart, type StoryRelationship } from './related-package';

export const vmlPictureRun = (id: string, style: string) =>
	`<w:r><w:pict xmlns:v="urn:schemas-microsoft-com:vml"><v:shape style="width:30pt;height:30pt;${style}">` +
	`<v:imagedata r:id="${id}"/></v:shape></w:pict></w:r>`;

export const invisiblePng = encodePng(1, 1, Uint8Array.of(214, 14, 51));

/** Word 16 displays both inline pictures, including the one styled as hidden. */
export function inspectVmlFixture(
	story: 'document' | 'header' | 'footer' | 'footnotes' | 'endnotes' = 'document',
) {
	const pictures = [
		['rIdInline', 'visibility:hidden', encodePng(1, 1, Uint8Array.of(0, 0, 255))],
		['rIdHidden', 'position:absolute;visibility:hidden', invisiblePng],
		['rIdFloat', 'position:absolute;visibility:visible', encodePng(1, 1, Uint8Array.of(0, 255, 0))],
		['rIdVisible', '', encodePng(1, 1, Uint8Array.of(0, 255, 255))],
	] as const;
	const runs = pictures.map(([id, style]) => vmlPictureRun(id, style)).join('');
	const paragraph = `<w:p><w:r><w:t>Pictures</w:t></w:r>${runs}</w:p>`;
	const media = pictures.map(([id, , content]) => ({
		name: `word/media/${id}.png`,
		contentType: 'image/png',
		content,
	}));
	const links: StoryRelationship[] = pictures.map(([id]) => [id, 'image', `media/${id}.png`]);
	if (story === 'document') return relatedPackage(paragraph, media, '<w:sectPr/>', links);
	const name = `word/${story}.xml`;
	if (story === 'header' || story === 'footer')
		return relatedPackage(
			'<w:p/>',
			[...media, storyPart(name, story, story === 'header' ? 'hdr' : 'ftr', paragraph, links)],
			`<w:sectPr><w:${story}Reference w:type="default" r:id="rId${story}"/></w:sectPr>`,
		);
	const note = story === 'footnotes' ? 'footnote' : 'endnote';
	return relatedPackage(`<w:p><w:r><w:${note}Reference w:id="1"/></w:r></w:p>`, [
		...media,
		storyPart(name, story, story, `<w:${note} w:id="1">${paragraph}</w:${note}>`, links),
	]);
}
