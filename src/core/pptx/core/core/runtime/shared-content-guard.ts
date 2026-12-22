/**
 * What another person in a shared session may put into the file this session saves.
 *
 * The model of a room slide keeps everything it was sent, so nothing is lost for the others. When
 * such a slide is written to this package, content that would act elsewhere (`acting-content`) is
 * left out unless this very package already had it, or the person at this page made it.
 *
 * @module core/core/runtime/shared-content-guard
 */
import type JSZip from 'jszip';

import { plainEquation } from '../../../../math/plain-equation';
import {
	parseRelationships,
	relationshipSource,
	resolvePartPath,
} from '../../../../opc/relationships';
import type { PptxSlide, XmlObject } from '../../types';
import type { ValueOrigins } from '../../utils/shared-model';
import { decodeXmlEntities } from '../../utils/xml-entities';
import {
	actionFact,
	commandFact,
	equationFact,
	findActing,
	isFields,
	targetFact,
	type LeftOutValue,
} from './acting-content';
import { dropInvalidMarkupNames } from './shared-markup-names';

export type { LeftOutValue };

const ATTRIBUTE = /\b(action|cmd|type)\s*=\s*(?:"([^"]*)"|'([^']*)')/gu;
const LINK_OR_COMMAND = /<[\w.-]*:?(hlinkClick|hlinkHover|hlinkMouseOver|cmd)\b([^>]*)>/gu;

/** What the runs of the equations in `node` have besides math and its look. */
function addEquationFacts(node: unknown, facts: Set<string>): void {
	if (Array.isArray(node)) {
		for (const item of node) addEquationFacts(item, facts);
	} else if (isFields(node)) {
		for (const [key, value] of Object.entries(node)) {
			if (/^(?:a14:m|m:oMath(?:Para)?|mc:AlternateContent)(?:#|$)/u.test(key)) {
				for (const item of [value].flat()) {
					plainEquation({ [key]: item }, (name, part) => {
						facts.add(equationFact(name, part));
						return true;
					});
				}
			}
			addEquationFacts(value, facts);
		}
	}
}

/**
 * What this package itself has: its actions, its media commands, its external targets, the slides
 * its links go to under whatever name, and what its equations hold besides math.
 */
async function readOwnFacts(
	zip: JSZip,
	parse: (xml: string) => XmlObject,
): Promise<ReadonlySet<string>> {
	const facts = new Set<string>();
	for (const name of Object.keys(zip.files)) {
		if (!/^ppt\/.*\.(?:xml|rels)$/iu.test(name)) continue;
		const part = await zip.file(name)?.async('string');
		if (!part) continue;
		if (name.toLowerCase().endsWith('.rels')) {
			const source = relationshipSource(name);
			for (const { mode, target, type } of parseRelationships(part).values()) {
				if (mode === 'External') facts.add(targetFact(target.trim()));
				else if (/\/(?:slide|hyperlink)$/iu.test(type)) {
					facts.add(targetFact(target.trim()));
					if (source !== undefined) facts.add(targetFact(resolvePartPath(source, target)));
				}
			}
			continue;
		}
		if (part.includes('oMath')) addEquationFacts(parse(part), facts);
		for (const [, tag, attributes = ''] of part.matchAll(LINK_OR_COMMAND)) {
			const values: Record<string, string> = {};
			for (const [, key = '', double, single] of attributes.matchAll(ATTRIBUTE)) {
				values[key] = decodeXmlEntities(double ?? single ?? '').trim();
			}
			facts.add(
				tag === 'cmd'
					? commandFact(values.type ?? '', values.cmd ?? '')
					: actionFact(values.action ?? ''),
			);
		}
	}
	return facts;
}

const ownFacts = new WeakMap<JSZip, ReadonlySet<string>>();

/** `next` is `previous` saved and opened again: what the first file had stays its own. */
export function continueOwnFacts(previous: JSZip, next: JSZip): void {
	const own = ownFacts.get(previous);
	if (own) ownFacts.set(next, own);
}

/**
 * Take what may not come from someone else out of `slides`, private copies about to be saved into
 * `zip`. `origins` knows what the person at this page made in the session, where that is known.
 * Returns what was left out, once for each field of an element.
 */
export async function guardSharedContent(
	zip: JSZip,
	slides: readonly PptxSlide[],
	parse: (xml: string) => XmlObject,
	origins?: ValueOrigins,
): Promise<LeftOutValue[]> {
	// Read once, before the first save changes the package: an undo can bring back what it had.
	let own = ownFacts.get(zip);
	if (!own) ownFacts.set(zip, (own = await readOwnFacts(zip, parse)));
	const facts = own;
	const mayStay = (fact: string): boolean => facts.has(fact) || origins?.isLocal(fact) === true;
	const unnamed = dropInvalidMarkupNames(slides);
	const findings = slides.flatMap(findActing);
	const leftOut = new Map<string, LeftOutValue>(
		unnamed.map((slideId) => [slideId, { slideId, field: 'markup' }]),
	);
	for (const { needs, remove, slideId, elementId, field } of findings) {
		if (needs.length > 0 && needs.every(mayStay)) continue;
		remove(mayStay);
		leftOut.set(JSON.stringify([slideId, elementId, field]), { slideId, elementId, field });
	}
	return [...leftOut.values()];
}
