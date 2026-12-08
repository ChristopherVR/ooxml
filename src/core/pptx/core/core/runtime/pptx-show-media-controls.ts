import type { XmlObject } from '../../types';
import { xmlAttr, xmlChild, xmlChildren } from '../../utils/xml-access';

const MEDIA_CONTROLS_URI = '{2FDB2607-1784-4EEB-B798-7EB5836EED8A}';
const POWERPOINT_2010_NS = 'http://schemas.microsoft.com/office/powerpoint/2010/main';
const PAYLOAD_LOCAL_NAME = 'showMediaCtrls';
const PAYLOAD = 'p14:showMediaCtrls';

const isMediaControlsExtension = (extension: XmlObject): boolean =>
	xmlAttr(extension, 'uri')?.toUpperCase() === MEDIA_CONTROLS_URI;

const payloadKey = (extension: XmlObject): string | undefined =>
	Object.keys(extension).find(
		(key) => !key.startsWith('@_') && key.split(':').at(-1) === PAYLOAD_LOCAL_NAME,
	);

export function readShowMediaControls(showPr: XmlObject): boolean | undefined {
	const extension = xmlChildren(xmlChild(showPr, 'p:extLst'), 'p:ext').find(
		isMediaControlsExtension,
	);
	const key = extension && payloadKey(extension);
	const value = key && xmlAttr(xmlChild(extension, key), 'val')?.trim();
	if (value === '1' || value === 'true') return true;
	if (value === '0' || value === 'false') return false;
	return undefined;
}

/** Update the documented PowerPoint 2010 extension without replacing its siblings. */
export function writeShowMediaControls(showPr: XmlObject, value: boolean): XmlObject {
	const list = xmlChild(showPr, 'p:extLst');
	const extensions = xmlChildren(list, 'p:ext');
	const index = extensions.findIndex(isMediaControlsExtension);
	const existing = extensions[index];
	const val = value ? '1' : '0';
	if (existing) {
		const key = payloadKey(existing) ?? PAYLOAD;
		const priorPayload = xmlChild(existing, key);
		const updated: XmlObject = { ...existing };
		updated[key] = {
			...(priorPayload ?? (key === PAYLOAD ? { '@_xmlns:p14': POWERPOINT_2010_NS } : {})),
			'@_val': val,
		};
		extensions[index] = updated;
	} else {
		extensions.push({
			'@_uri': MEDIA_CONTROLS_URI,
			[PAYLOAD]: { '@_xmlns:p14': POWERPOINT_2010_NS, '@_val': val },
		});
	}
	return { ...list, 'p:ext': extensions };
}
