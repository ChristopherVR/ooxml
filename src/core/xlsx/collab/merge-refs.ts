// Which sheets, tables and names the formulas, rules, charts and other content of an entry name.
// Where one version moved, renamed or removed what another entry refers to, both have to come from
// the same version.
import { decodeXmlEntities } from '../../xml/lite-doc';
import { safeTokens } from '../formula/transform';
import { parseKey, type VersionEntries } from './merge-entries';
import type { Role } from './merge-roles';
import type { Change } from './merge-walk';
import { isRecord } from './schema';

/** What an entry names, in lower case. */
export interface Mentions {
	sheets: ReadonlySet<string>;
	/** Tables and defined names. */
	words: ReadonlySet<string>;
	/** A reference through several sheets can be to any of them. */
	isAnySheet: boolean;
	isExternal: boolean;
}

/** Excel's limit for a formula; longer texts (embedded data) are none. */
const MAX_FORMULA = 8_192;

/** Every text in a value, and the texts and attributes of markup. */
export function* textsOf(value: unknown): Generator<string> {
	if (typeof value === 'string') {
		if (!value.startsWith('<')) yield value;
		else
			for (const part of value.split(/["<>]+/u))
				if (part.trim()) yield decodeXmlEntities(part) ?? part;
	} else if (value instanceof Map) for (const item of value.values()) yield* textsOf(item);
	else if (Array.isArray(value)) for (const item of value) yield* textsOf(item);
	else if (isRecord(value)) for (const item of Object.values(value)) yield* textsOf(item);
}

function read(texts: Iterable<string>): Mentions {
	const sheets = new Set<string>();
	const words = new Set<string>();
	let isAnySheet = false;
	let isExternal = false;
	for (const text of texts) {
		if (text.length > MAX_FORMULA) continue;
		for (const { kind, prefix, value } of safeTokens(text) ?? []) {
			if (prefix?.book !== undefined) isExternal = true;
			else if (prefix?.sheet2 !== undefined) isAnySheet = true;
			else if (prefix?.sheet !== undefined) sheets.add(prefix.sheet.toLowerCase());
			if ((kind === 'name' || kind === 'structured') && typeof value === 'string')
				words.add(value.toLowerCase());
		}
	}
	return { sheets, words, isAnySheet, isExternal };
}

/** The markup of a group of parts names sheets in many forms, so its text is searched instead. */
class RoleMentions implements Mentions {
	readonly isExternal = false;
	readonly isAnySheet = false;
	readonly sheets: ReadonlySet<string>;
	readonly words: ReadonlySet<string>;
	constructor(texts: readonly string[]) {
		const has = (find: (text: string, name: string) => boolean) =>
			({ has: (name: string) => texts.some((text) => find(text, name)) }) as ReadonlySet<string>;
		this.sheets = has(
			(text, name) =>
				text.includes(`${name}!`) ||
				text.includes(`${name.replace(/'/gu, "''")}'!`) ||
				text.includes(`sheet="${name}"`),
		);
		this.words = has((text, name) => text.includes(name));
	}
}

export class MentionIndex {
	private readonly known = new Map<string, Mentions>();
	constructor(private readonly versions: readonly VersionEntries[]) {}

	/** What an entry names in a version. */
	of(version: number, key: string): Mentions {
		const id = `${version} ${key}`;
		let mentions = this.known.get(id);
		if (!mentions) this.known.set(id, (mentions = this.read(this.versions[version]!, key)));
		return mentions;
	}

	private read(version: VersionEntries, key: string): Mentions {
		const role = roleAt(version, key);
		if (role) {
			const xml = [...role.parts]
				.filter((part) => /\.(?:xml|vml)$/iu.test(part))
				.map((part) => version.own.raw(part) ?? '');
			return new RoleMentions(xml.map((text) => (decodeXmlEntities(text) ?? text).toLowerCase()));
		}
		const value = version.entries.get(key);
		const { kind } = parseKey(key);
		if (kind === 'cells')
			return read(isRecord(value) && typeof value.f === 'string' ? [value.f] : []);
		if (kind === 'notes' || kind === 'rows' || kind === 'cols' || kind === 'merges')
			return read([]);
		if (key.startsWith('book/properties.')) return read([]);
		return read(textsOf(value));
	}

	/** The changed entries, except those of `outside`, that name something in any version. */
	naming(
		changes: ReadonlyMap<string, Change>,
		isNamed: (mentions: Mentions) => boolean,
		outside?: string,
	): string[] {
		return [...changes.keys()].filter(
			(key) =>
				!(outside !== undefined && belongsTo(key, outside)) &&
				this.versions.some((_, at) => isNamed(this.of(at, key))),
		);
	}
}

export const namesSheet =
	(name: string) =>
	({ sheets, isAnySheet }: Mentions): boolean =>
		isAnySheet || sheets.has(name.toLowerCase());
export const namesWord =
	(name: string) =>
	({ words }: Mentions): boolean =>
		words.has(name.toLowerCase());

/** Whether an entry is one of a sheet, or a name that only this sheet has. */
export function belongsTo(key: string, sheet: string): boolean {
	const { scope, id } = parseKey(key);
	return scope !== 'book' && id === sheet;
}

/** The group of parts behind an entry. */
function roleAt(version: VersionEntries, key: string): Role | undefined {
	const { scope, id, kind, name } = parseKey(key);
	if (scope === 'book') return version.bookRoles.get(name);
	if (kind !== 'role') return undefined;
	const roles = version.sheets.get(id)?.roles;
	return name === 'drawing' ? roles?.drawing : name === 'print' ? roles?.print : roles?.other;
}
