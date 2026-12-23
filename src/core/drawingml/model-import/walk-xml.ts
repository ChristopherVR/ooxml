import { decodeXmlEntities } from '../../xml/lite-doc';
import { xmlTagAttributes, xmlTags } from '../../xml/tags';
import { damaged } from './source-model';

const MAX_DEPTH = 64;
/** Copied for each element that declares one more, so few keep the walk linear. */
const MAX_PREFIXES = 64;

/** An element as it opens. Its content follows in later calls. */
export interface OpenElement {
	readonly namespace: string;
	readonly local: string;
	/** An attribute by its local name, in `namespace` when given and in none otherwise. */
	attribute(name: string, namespace?: string): string | undefined;
	/** The namespace a prefix stands for here. */
	namespaceOf(prefix: string): string | undefined;
}

interface Scope {
	readonly name: string;
	readonly element: OpenElement;
	readonly prefixes: ReadonlyMap<string, string>;
}

/**
 * Goes through the elements of a part in order without building a tree, since a mesh is millions
 * of them. A document type declaration, which OPC forbids, and markup that does not nest fail.
 */
export function walkXml(
	xml: string,
	open: (element: OpenElement, parent: OpenElement | undefined) => void,
	close: (element: OpenElement) => void,
): void {
	if (/<!DOCTYPE|<!ENTITY/i.test(xml)) damaged('The model declares a document type.');
	const stack: Scope[] = [];
	let roots = 0;
	for (const tag of xmlTags(xml)) {
		const parent = stack.at(-1);
		if (tag.closing) {
			if (parent?.name !== tag.name) damaged('The XML of the model does not nest.');
			close(stack.pop()!.element);
			continue;
		}
		if (!parent && ++roots > 1) damaged('The XML of the model has two roots.');
		if (stack.length >= MAX_DEPTH) damaged('The XML of the model nests too deeply.');
		const attributes =
			xmlTagAttributes(tag.attributes) ?? damaged('A tag of the model is malformed.');
		const prefixes = declared(attributes, parent?.prefixes);
		const element = openElement(tag.name, attributes, prefixes);
		open(element, parent?.element);
		if (tag.selfClosing) close(element);
		else stack.push({ name: tag.name, element, prefixes });
	}
	if (stack.length || !roots) damaged('The XML of the model is cut short.');
}

const NO_PREFIXES: ReadonlyMap<string, string> = new Map();

function declared(
	attributes: ReadonlyMap<string, string>,
	outer: ReadonlyMap<string, string> = NO_PREFIXES,
): ReadonlyMap<string, string> {
	let prefixes: Map<string, string> | undefined;
	for (const [name, value] of attributes) {
		if (name !== 'xmlns' && !name.startsWith('xmlns:')) continue;
		prefixes ??= new Map(outer);
		prefixes.set(name.slice(6), text(value));
		if (prefixes.size > MAX_PREFIXES) damaged('The model declares too many namespaces.');
	}
	return prefixes ?? outer;
}

function openElement(
	name: string,
	attributes: ReadonlyMap<string, string>,
	prefixes: ReadonlyMap<string, string>,
): OpenElement {
	const colon = name.indexOf(':');
	return {
		namespace: prefixes.get(colon < 0 ? '' : name.slice(0, colon)) ?? '',
		local: name.slice(colon + 1),
		namespaceOf: (prefix) => prefixes.get(prefix),
		attribute(wanted, namespace) {
			if (!namespace) {
				const value = attributes.get(wanted);
				return value === undefined ? undefined : text(value);
			}
			for (const [key, value] of attributes) {
				const at = key.indexOf(':');
				if (at > 0 && key.slice(at + 1) === wanted && prefixes.get(key.slice(0, at)) === namespace)
					return text(value);
			}
			return undefined;
		},
	};
}

const text = (value: string): string =>
	decodeXmlEntities(value)?.trim() ?? damaged('A character reference of the model is not valid.');
