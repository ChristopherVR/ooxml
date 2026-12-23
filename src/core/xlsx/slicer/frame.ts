import { NS, children, elements, first, type XmlElement } from '../../xml/index';
import type { DrawingAnchor, SlicerFrameObject } from '../model';
import { SLICER_FRAME_URI, TIMELINE_FRAME_URI } from './frame-xml';

/** Reads a slicer or timeline frame (`mc:AlternateContent` > `xdr:graphicFrame`), or undefined. */
export function readSlicerFrame(
	content: XmlElement,
	anchor: DrawingAnchor,
	sourceXml: string,
): SlicerFrameObject | undefined {
	for (const choice of children(content, 'Choice', NS.mc)) {
		const frame = first(choice, 'graphicFrame', NS.xdr);
		const data = first(first(frame, 'graphic', NS.a), 'graphicData', NS.a);
		const uri = data?.getAttribute('uri');
		if (uri !== SLICER_FRAME_URI && uri !== TIMELINE_FRAME_URI) continue;
		const name = data ? elements(data)[0]?.getAttribute('name') : undefined;
		if (!name) return undefined;
		return uri === SLICER_FRAME_URI
			? { kind: 'slicer', anchor, name, sourceXml }
			: { kind: 'timeline', anchor, name, sourceXml };
	}
	return undefined;
}
