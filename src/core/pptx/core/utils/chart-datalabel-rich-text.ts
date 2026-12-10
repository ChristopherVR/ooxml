/**
 * Builds the `c:tx` of a data label with literal text, keeping the run
 * formatting PowerPoint authored.
 *
 * @module utils/chart-datalabel-rich-text
 */

import type { XmlObject } from '../types';
import type { GetLocalName } from './chart-title-xml-ops';
import { collectAllText, findKey } from './chart-title-xml-ops';

/** The first element of a child that may repeat. */
function firstNode(value: unknown): XmlObject | undefined {
	const item = Array.isArray(value) ? value[0] : value;
	return item && typeof item === 'object' ? (item as XmlObject) : undefined;
}

/** `parent`'s first child with the local name `local`. */
function child(
	parent: XmlObject,
	local: string,
	getLocalName: GetLocalName,
): XmlObject | undefined {
	const key = findKey(parent, local, getLocalName);
	return key ? firstNode(parent[key]) : undefined;
}

/**
 * The run properties edited label text should keep: the first run's, else the
 * first field's, else the paragraph's end-of-paragraph properties.
 */
function labelRunProperties(
	paragraph: XmlObject,
	getLocalName: GetLocalName,
): XmlObject | undefined {
	for (const local of ['r', 'fld']) {
		const runNode = child(paragraph, local, getLocalName);
		const rPr = runNode ? child(runNode, 'rPr', getLocalName) : undefined;
		if (rPr) {
			return rPr;
		}
	}
	return child(paragraph, 'endParaRPr', getLocalName);
}

/**
 * The text of a `c:rich`: its paragraphs' runs and fields, one line per `a:p`
 * (PowerPoint draws "Yes" over "79%" for two paragraphs).
 */
export function richParagraphText(rich: XmlObject, getLocalName: GetLocalName): string {
	const key = findKey(rich, 'p', getLocalName);
	const value = key ? rich[key] : undefined;
	const paragraphs = (Array.isArray(value) ? value : [value]).filter(
		(item): item is XmlObject => !!item && typeof item === 'object',
	);
	return (paragraphs.length > 0 ? paragraphs : [rich])
		.map((paragraph) => {
			const values: string[] = [];
			collectAllText(paragraph, getLocalName, values);
			return values.join('');
		})
		.join('\n');
}

/**
 * The `c:tx` for a label with literal text.
 *
 * An authored `c:rich` whose text is unchanged is kept as it is. When the text
 * was edited, it is written as one run that keeps the first run's `a:rPr`, and
 * the first paragraph keeps its `a:pPr` and `a:endParaRPr`, so the label keeps
 * its font, size and colour. Each line of the text is a paragraph. A label with
 * no `c:rich` gets a plain one.
 */
export function buildDataLabelTx(
	existingTx: XmlObject | undefined,
	text: string,
	getLocalName: GetLocalName,
): XmlObject {
	const richKey = existingTx ? findKey(existingTx, 'rich', getLocalName) : undefined;
	const rich = richKey ? firstNode(existingTx?.[richKey]) : undefined;
	if (!existingTx || !richKey || !rich) {
		const lines = text.split('\n').map((line) => ({ 'a:r': { 'a:t': line } }));
		return {
			'c:rich': { 'a:bodyPr': {}, 'a:lstStyle': {}, 'a:p': lines.length === 1 ? lines[0] : lines },
		};
	}
	if (richParagraphText(rich, getLocalName) === text) {
		return existingTx;
	}
	const pKey = findKey(rich, 'p', getLocalName) ?? 'a:p';
	const paragraph = firstNode(rich[pKey]) ?? {};
	const pPr = child(paragraph, 'pPr', getLocalName);
	const rPr = labelRunProperties(paragraph, getLocalName);
	const endParaRPr = child(paragraph, 'endParaRPr', getLocalName);
	const newParagraphs = text.split('\n').map((line) => {
		const newParagraph: XmlObject = {};
		if (pPr) {
			newParagraph['a:pPr'] = pPr;
		}
		newParagraph['a:r'] = rPr ? { 'a:rPr': rPr, 'a:t': line } : { 'a:t': line };
		if (endParaRPr) {
			newParagraph['a:endParaRPr'] = endParaRPr;
		}
		return newParagraph;
	});
	const newRich: XmlObject = { ...rich };
	newRich[pKey] = newParagraphs.length === 1 ? newParagraphs[0] : newParagraphs;
	const tx: XmlObject = { ...existingTx };
	tx[richKey] = newRich;
	return tx;
}
