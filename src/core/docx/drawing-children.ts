// Finds the drawing a run holds, for the reader and the writer: this file stays free of the
// writer's modules, which a document that is only opened does not need.
import { isOleDrawing } from './drawing-payload';
import { isElement, named, type XmlElement } from './xml';

/** The drawing in an `mc:AlternateContent` run child: the `mc:Choice` Word 2010+ reads. */
export function alternateContentDrawing(content: XmlElement): XmlElement | undefined {
	const choice = Array.from(content.childNodes)
		.filter(isElement)
		.find((node) => node.localName === 'Choice');
	return choice && findDrawingChild(choice);
}

export function findDrawingChild(run: XmlElement | undefined): XmlElement | undefined {
	if (!run) return undefined;
	for (const child of Array.from(run.childNodes)) {
		if (!isElement(child)) continue;
		if (named(child, 'drawing') || named(child, 'pict') || isOleDrawing(child)) return child;
		if (child.localName === 'AlternateContent') {
			const inner = alternateContentDrawing(child);
			if (inner) return inner;
		}
	}
	return undefined;
}
