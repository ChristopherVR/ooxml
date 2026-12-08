import type { PptxPresentationProperties, XmlObject } from '../../types';
import { colorsEqual } from '../../utils/color-xml-preservation';
import { xmlAttr, xmlChild, xmlChildren } from '../../utils/xml-access';

const MEDIA_CONTROLS_URI = '{2FDB2607-1784-4EEB-B798-7EB5836EED8A}';
const POWERPOINT_2010_NS = 'http://schemas.microsoft.com/office/powerpoint/2010/main';
const LASER_COLOR_URI = '{EC167BDD-8182-4AB7-AECC-EB403E3ABB37}';
const MEDIA_CONTROLS = { uri: MEDIA_CONTROLS_URI, localName: 'showMediaCtrls' };
const LASER_COLOR = { uri: LASER_COLOR_URI, localName: 'laserClr' };

const BROWSE_MODE = { uri: '{F99C55AA-B7CB-42B0-86F8-08522FDF87E8}', localName: 'browseMode' };

interface ShowExtension {
	uri: string;
	localName: string;
}

function locateExtension(showPr: XmlObject, kind: ShowExtension) {
	const list = xmlChild(showPr, 'p:extLst');
	const extensions = xmlChildren(list, 'p:ext');
	const index = extensions.findIndex((node) => xmlAttr(node, 'uri')?.toUpperCase() === kind.uri);
	const extension = extensions[index];
	const key =
		extension &&
		Object.keys(extension).find(
			(name) => !name.startsWith('@_') && name.split(':').at(-1) === kind.localName,
		);
	return { list, extensions, index, extension, key, payload: key && xmlChild(extension, key) };
}

/** Update one extension payload without replacing its siblings. */
function writeExtension(
	showPr: XmlObject,
	kind: ShowExtension,
	updatePayload: (prior: XmlObject) => XmlObject,
): XmlObject {
	const { list, extensions, index, extension, key, payload } = locateExtension(showPr, kind);
	const updated: XmlObject = { ...(extension ?? { '@_uri': kind.uri }) };
	updated[key ?? `p14:${kind.localName}`] = updatePayload(
		payload || { '@_xmlns:p14': POWERPOINT_2010_NS },
	);
	if (index >= 0) extensions[index] = updated;
	else extensions.push(updated);
	return { ...list, 'p:ext': extensions };
}

function readExtensionBoolean(
	showPr: XmlObject,
	kind: ShowExtension,
	name: string,
): boolean | undefined {
	const { payload } = locateExtension(showPr, kind);
	const value = payload && xmlAttr(payload, name)?.trim();
	if (value === '1' || value === 'true') return true;
	if (value === '0' || value === 'false') return false;
	return undefined;
}

export function readShowMediaControls(showPr: XmlObject): boolean | undefined {
	return readExtensionBoolean(showPr, MEDIA_CONTROLS, 'val');
}

export function readShowBrowseStatus(showPr: XmlObject): boolean | undefined {
	return readExtensionBoolean(showPr, BROWSE_MODE, 'showStatus');
}

export function readLaserPointerColor(
	showPr: XmlObject,
	properties: PptxPresentationProperties,
	parseColor?: (color: XmlObject) => string | undefined,
): void {
	const { payload } = locateExtension(showPr, LASER_COLOR);
	if (!payload) return;
	const rgb = xmlAttr(xmlChild(payload, 'a:srgbClr'), 'val')?.trim();
	const color =
		parseColor?.(payload) || (rgb && /^\p{ASCII_Hex_Digit}{6}$/u.test(rgb) ? `#${rgb}` : undefined);
	if (color) {
		properties.laserPointerColor = color;
		properties.laserPointerColorOriginal = color;
	}
}

export function writeShowExtensions(
	showPr: XmlObject,
	properties: PptxPresentationProperties,
): XmlObject | undefined {
	let current = showPr;
	if (properties.showMediaControls !== undefined) {
		const ext = writeExtension(current, MEDIA_CONTROLS, (prior) => ({
			...prior,
			'@_val': properties.showMediaControls ? '1' : '0',
		}));
		current = { ...current, 'p:extLst': ext };
	}
	if (properties.showBrowseStatus !== undefined) {
		const ext = writeExtension(current, BROWSE_MODE, (prior) => ({
			...prior,
			'@_showStatus': properties.showBrowseStatus ? '1' : '0',
		}));
		current = { ...current, 'p:extLst': ext };
	}
	const color = properties.laserPointerColor;
	if (color && /^#?[a-f0-9]{6}$/iu.test(color)) {
		const { payload } = locateExtension(current, LASER_COLOR);
		if (!payload || !colorsEqual(properties.laserPointerColorOriginal, color)) {
			const ext = writeExtension(current, LASER_COLOR, (prior) => ({
				...Object.fromEntries(Object.entries(prior).filter(([key]) => key.startsWith('@_'))),
				'a:srgbClr': { '@_val': color.replace('#', '').toUpperCase() },
			}));
			current = { ...current, 'p:extLst': ext };
		}
	}
	return xmlChild(current, 'p:extLst');
}
