/**
 * The content of a slide that would act when its file is opened or clicked elsewhere: a program, a
 * macro, a file link, an OLE command, files linked from another machine. Each such value has a
 * fact, a text by which the same value is known in a package (`shared-content-guard`) and in a
 * shared session (`editor/render/collaboration-room-values`).
 *
 * @module core/core/runtime/acting-content
 */
import { plainEquation } from '../../../../math/plain-equation';
import { hyperlinkPolicy } from '../../../../opc/safe-href';
import {
	stripXmlOrderMarkers,
	stripXmlOrderSuffix,
} from '../../geometry/custom-geometry-command-order';
import { filterCarriedLinks, readCarriedHeader, type CarriedLink } from '../../carried/format';
import type { PptxElement, PptxSlide } from '../../types';
import { isTemplateElementId } from '../../utils/group-ops';
import { isExternalTarget, isInternalSlideTarget } from '../builders/PptxSlideRelationshipRegistry';
import { isMarkupField } from './shared-markup-names';

/** One value that was left out of the saved slide. */
export interface LeftOutValue {
	readonly slideId: string;
	readonly elementId?: string | undefined;
	readonly field: string;
}

export interface Finding extends LeftOutValue {
	/** What this package must have for the value to stay; without any it never stays. */
	readonly needs: readonly string[];
	/** Take it out; `mayStay` answers for a value of which a part may stay. */
	readonly remove: (mayStay: (fact: string) => boolean) => void;
}

/** Commands of the slide show itself. */
const SHOW_ACTION =
	/^ppaction:\/\/(?:hlinksldjump|hlinkshowjump|customshow|noaction|media)(?:[?/]|$)/iu;
/** What a timing command may do to a sound or video of the slide. */
const MEDIA_COMMAND = /^(?:play|playFrom\([\d.]*\)|pause|resume|stop|togglePause)$/u;
const RAW_LINKS: ReadonlySet<string> = new Set(['hlinkClick', 'hlinkHover', 'hlinkMouseOver']);
const PART_FIELDS: ReadonlySet<string> = new Set([
	'mediaPath',
	'embeddedMediaPath',
	'posterFramePath',
	'imagePath',
	'svgPath',
	'modelPath',
	'soundPath',
]);

export type Fields = Record<string, unknown>;

export const isFields = (value: unknown): value is Fields =>
	typeof value === 'object' &&
	value !== null &&
	!Array.isArray(value) &&
	!ArrayBuffer.isView(value) &&
	!(value instanceof ArrayBuffer);

/** A value as it is written: the serializer takes its order marks out of values too. */
const text = (value: unknown): string =>
	typeof value === 'string' ? stripXmlOrderMarkers(value).trim() : '';
const localName = (key: string): string => stripXmlOrderSuffix(key.slice(key.indexOf(':') + 1));

export const isShowAction = (action: string): boolean => action === '' || SHOW_ACTION.test(action);

/** Whether a timing command stays inside the show: an event, or a sound or video of the slide. */
export const isShowCommand = (type: string, command: string): boolean =>
	type === 'evt' || (type === 'call' && MEDIA_COMMAND.test(command));

/** Addresses anyone may link to: the web, mail, telephone and slides of this deck. */
function isPlainLink(target: string): boolean {
	return (
		target === '' ||
		target.startsWith('#') ||
		isInternalSlideTarget(target) ||
		// A relationship the reader could not follow.
		/^rId\d+$/u.test(target) ||
		SHOW_ACTION.test(target) ||
		hyperlinkPolicy(target, { additionalOpenSchemes: ['tel'] }).open
	);
}

const isWeb = (target: string): boolean => /^https?:\/\//iu.test(target);
const isElsewhere = (target: string): boolean =>
	isExternalTarget(target) || /^(?:[\\/]{2}|[a-z]:[\\/])/iu.test(target);

/** Whether anyone may bring this address among the parts of a pasted element. */
export const isPlainCarriedLink = ({ type, target }: CarriedLink): boolean =>
	type.endsWith('/hyperlink')
		? isPlainLink(text(target))
		: /\/(?:image|media|audio|video)$/u.test(type) && isWeb(text(target));

export const actionFact = (action: string): string => `action ${action}`;
export const targetFact = (target: string): string => `target ${target}`;
export const equationFact = (key: string, value: unknown): string =>
	stripXmlOrderMarkers(`equation ${key} ${JSON.stringify(value)}`);
export const commandFact = (type: string, command: string): string => `command ${type} ${command}`;

/**
 * Everything in `slide`, a private copy, that is not free to come from someone else. An inherited
 * shape at the top level is the original object, written into its layout or master: taking
 * anything out of it takes the shape off the copy instead of changing it.
 */
export function findActing(slide: PptxSlide): Finding[] {
	const findings: Finding[] = [];
	let inherited: PptxElement | undefined;
	const add = (finding: Finding): void => {
		const element = inherited;
		const remove = element
			? (): void => void (slide.elements = slide.elements.filter((other) => other !== element))
			: finding.remove;
		findings.push({ ...finding, remove });
	};
	const own = new WeakSet<object>();
	let seen = own;

	const visit = (
		value: unknown,
		elementId: string | undefined,
		raw: boolean,
		dropTiming: (() => void) | undefined,
	): void => {
		if (Array.isArray(value)) {
			for (const item of value) visit(item, elementId, raw, dropTiming);
			return;
		}
		if (!isFields(value) || seen.has(value)) return;
		seen.add(value);
		let owner = elementId;
		if (!raw && typeof value.id === 'string' && typeof value.type === 'string') {
			owner = value.id;
			if (value.type === 'ole') checkOle(value, owner);
		}
		const found = (field: string, needs: string[], remove: Finding['remove']): void => {
			add({ slideId: slide.id, elementId: owner, field, needs, remove });
		};
		for (const [key, child] of Object.entries(value)) {
			const drop = (): void => void delete value[key];
			if (key === 'equationXml' || key === 'equationSourceXml') {
				const foreign: string[] = [];
				plainEquation(child, (name, part) => foreign.push(equationFact(name, part)) > 0);
				if (foreign.length || plainEquation(child, () => true) === undefined) {
					found('equation', foreign, (mayStay) => {
						const kept = plainEquation(child, (name, part) => mayStay(equationFact(name, part)));
						if (kept === undefined) delete value[key];
						else value[key] = kept;
					});
				}
			}
			if (key === 'carriedParts' && !raw && typeof child === 'string') {
				const links = readCarriedHeader(child)?.links.filter((link) => !isPlainCarriedLink(link));
				if (links?.length) {
					const factOf = (link: CarriedLink): string => targetFact(text(link.target));
					found(key, links.map(factOf), (mayStay) => {
						value[key] = filterCarriedLinks(
							child,
							(link) => isPlainCarriedLink(link) || mayStay(factOf(link)),
						);
					});
				}
			}
			const local = localName(key);
			if (RAW_LINKS.has(local)) {
				for (const link of [child].flat()) {
					const action = isFields(link) ? text(link['@_action']) : '';
					if (!isShowAction(action)) found('action', [actionFact(action)], drop);
				}
			} else if (key === 'actionClick' || key === 'actionHover') {
				checkAction(child, key, found, drop);
			} else if (key === 'hyperlink' || key === 'hyperlinkMouseOver') {
				const target = text(child);
				if (!isPlainLink(target)) {
					const fact = /^ppaction:/iu.test(target) ? actionFact : targetFact;
					found('hyperlink', [fact(target)], drop);
				}
			} else if (key === 'hyperlinkAction') {
				const action = text(child);
				if (!isShowAction(action)) {
					found('hyperlink', [actionFact(action)], () => {
						delete value.hyperlinkAction;
						delete value.hyperlink;
					});
				}
			} else if (PART_FIELDS.has(key)) {
				const target = text(child);
				if (isElsewhere(target) && !isWeb(target)) found(key, [targetFact(target)], drop);
			} else if (local === 'cmd' && raw) {
				for (const command of [child].flat()) {
					if (!isFields(command)) continue;
					const type = text(command['@_type']);
					const name = text(command['@_cmd']);
					if (isShowCommand(type, name)) continue;
					found('animations', [commandFact(type, name)], dropTiming ?? drop);
				}
			}
			const timing = key === 'rawTiming' || local === 'timing' ? drop : dropTiming;
			visit(child, owner, raw || isMarkupField(key), timing);
		}
	};

	const checkOle = (element: Fields, elementId: string): void => {
		const target = text(element.externalPath);
		if (!target) return;
		add({
			slideId: slide.id,
			elementId,
			field: 'externalPath',
			needs: [targetFact(target)],
			remove: () => void delete element.externalPath,
		});
	};

	for (const element of slide.elements ?? []) {
		if (isTemplateElementId(element.id)) {
			// Two of them can hold the same markup, and then both have to go.
			inherited = element;
			seen = new WeakSet();
			visit(element, undefined, false, undefined);
			own.add(element);
		}
		inherited = undefined;
		seen = own;
		visit(element, undefined, false, undefined);
	}
	visit(slide, undefined, false, undefined);
	return findings;
}

/** What {@link findActing} asks about in a slide, or in a part of one such as its text runs. */
export const actingFacts = (value: object): string[] =>
	findActing(value as PptxSlide).flatMap(({ needs }) => needs);

function checkAction(
	action: unknown,
	field: string,
	found: (field: string, needs: string[], remove: () => void) => void,
	drop: () => void,
): void {
	if (!isFields(action)) return;
	const verb = text(action.action);
	const url = text(action.url);
	const needs: string[] = [];
	if (!isShowAction(verb)) needs.push(actionFact(verb));
	if (!isPlainLink(url)) needs.push(targetFact(url));
	if (needs.length) found(field, needs, drop);
}
