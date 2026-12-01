import JSZip from 'jszip';

import { buildBlankPresentationArchive } from 'ooxml-core/pptx';

/**
 * A deck whose layouts each paint a different kind of background, none of
 * them used by a slide, so their parts are first read for a gallery preview.
 * The master paints a picture of its own, which only the layout without a
 * `p:bg` inherits.
 */
export const LAYOUT_BACKGROUNDS = {
	ownPicture: { path: 'ppt/slideLayouts/slideLayout2.xml', name: 'Red Picture Layout' },
	inheritedPicture: { path: 'ppt/slideLayouts/slideLayout3.xml', name: 'Master Picture Layout' },
	solid: { path: 'ppt/slideLayouts/slideLayout4.xml', name: 'Yellow Solid Layout' },
	gradient: { path: 'ppt/slideLayouts/slideLayout5.xml', name: 'Red Blue Gradient Layout' },
	pattern: { path: 'ppt/slideLayouts/slideLayout6.xml', name: 'Pattern Layout' },
} as const;

const MASTER_PATH = 'ppt/slideMasters/slideMaster1.xml';

/** One-pixel PNGs, stretched over the slide when painted. */
export const LAYOUT_PICTURE_RGB = [255, 0, 0] as const;
export const MASTER_PICTURE_RGB = [0, 160, 0] as const;
const LAYOUT_PICTURE_PNG =
	'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGP4z8AAAAMBAQDJ/pLvAAAAAElFTkSuQmCC';
const MASTER_PICTURE_PNG =
	'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGNgWMAAAAFEAKH5ZOq+AAAAAElFTkSuQmCC';

export const SOLID_RGB = [255, 255, 0] as const;
export const GRADIENT_START_RGB = [255, 0, 0] as const;
export const GRADIENT_END_RGB = [0, 0, 255] as const;
export const PATTERN_FOREGROUND_RGB = [0x11, 0x22, 0x33] as const;
export const PATTERN_BACKGROUND_RGB = [0xff, 0xee, 0xdd] as const;

function hex(rgb: readonly number[]): string {
	return rgb
		.map((channel) => channel.toString(16).padStart(2, '0'))
		.join('')
		.toUpperCase();
}

const pictureBackground =
	'<p:bg><p:bgPr><a:blipFill dpi="0" rotWithShape="1"><a:blip r:embed="rIdBg"/>' +
	'<a:srcRect/><a:stretch><a:fillRect/></a:stretch></a:blipFill><a:effectLst/></p:bgPr></p:bg>';
const solidBackground = `<p:bg><p:bgPr><a:solidFill><a:srgbClr val="${hex(SOLID_RGB)}"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>`;
const gradientBackground =
	`<p:bg><p:bgPr><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="${hex(GRADIENT_START_RGB)}"/></a:gs>` +
	`<a:gs pos="100000"><a:srgbClr val="${hex(GRADIENT_END_RGB)}"/></a:gs></a:gsLst><a:lin ang="0" scaled="0"/>` +
	'</a:gradFill><a:effectLst/></p:bgPr></p:bg>';
const patternBackground =
	`<p:bg><p:bgPr><a:pattFill prst="pct20"><a:fgClr><a:srgbClr val="${hex(PATTERN_FOREGROUND_RGB)}"/></a:fgClr>` +
	`<a:bgClr><a:srgbClr val="${hex(PATTERN_BACKGROUND_RGB)}"/></a:bgClr></a:pattFill><a:effectLst/></p:bgPr></p:bg>`;

function relsPath(partPath: string): string {
	const slash = partPath.lastIndexOf('/');
	return `${partPath.slice(0, slash)}/_rels/${partPath.slice(slash + 1)}.rels`;
}

async function editPart(zip: JSZip, path: string, edit: (xml: string) => string): Promise<void> {
	zip.file(path, edit(await zip.file(path)!.async('string')));
}

/** Replace the part's background (or add one) and optionally rename it. */
async function setBackground(
	zip: JSZip,
	partPath: string,
	background: string,
	name?: string,
): Promise<void> {
	await editPart(zip, partPath, (xml) =>
		xml
			.replace(/<p:bg>[\s\S]*?<\/p:bg>/u, '')
			.replace(/<p:cSld\b[^>]*>/u, `${name ? `<p:cSld name="${name}">` : '$&'}${background}`),
	);
}

async function rename(zip: JSZip, partPath: string, name: string): Promise<void> {
	await editPart(zip, partPath, (xml) =>
		xml.replace(/<p:cSld\b[^>]*>/u, `<p:cSld name="${name}">`),
	);
}

async function addPicture(zip: JSZip, partPath: string, mediaName: string, png: string) {
	await editPart(zip, relsPath(partPath), (xml) =>
		xml.replace(
			'</Relationships>',
			`<Relationship Id="rIdBg" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${mediaName}"/></Relationships>`,
		),
	);
	zip.file(`ppt/media/${mediaName}`, png, { base64: true });
}

export async function buildLayoutBackgroundsDeck(): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(
		await buildBlankPresentationArchive({ initialSlideCount: 1, title: 'Layout backgrounds' }),
	);
	const { ownPicture, inheritedPicture, solid, gradient, pattern } = LAYOUT_BACKGROUNDS;
	await setBackground(zip, MASTER_PATH, pictureBackground);
	await addPicture(zip, MASTER_PATH, 'master-background.png', MASTER_PICTURE_PNG);
	await setBackground(zip, ownPicture.path, pictureBackground, ownPicture.name);
	await addPicture(zip, ownPicture.path, 'layout-background.png', LAYOUT_PICTURE_PNG);
	await rename(zip, inheritedPicture.path, inheritedPicture.name);
	await setBackground(zip, solid.path, solidBackground, solid.name);
	await setBackground(zip, gradient.path, gradientBackground, gradient.name);
	await setBackground(zip, pattern.path, patternBackground, pattern.name);
	await editPart(zip, '[Content_Types].xml', (xml) =>
		xml.includes('Extension="png"')
			? xml
			: xml.replace('</Types>', '<Default Extension="png" ContentType="image/png"/></Types>'),
	);
	return zip.generateAsync({ type: 'uint8array' });
}
