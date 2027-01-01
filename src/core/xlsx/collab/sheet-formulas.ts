import { prefixText, safeTokens } from '../formula/ref-text';
import { joinTokens } from '../formula/tokenizer';
import type { Workbook } from '../model';
import { sheetNameProblem } from '../workbook';
import { isRecord } from './schema';
import type { SheetEntry } from './sheets';

/** Remember which tab a formula meant, even when two tabs later share a
 * name. The plain formula remains readable by older editors. */
export class SheetFormulas {
	private names?: Map<string, string>;
	private keys?: Map<string, string>;
	constructor(
		private readonly entries: readonly SheetEntry[],
		private readonly writing?: { workbook: Workbook; keys: readonly string[] },
	) {}

	// Most cells have no sheet-qualified references. Build the corresponding
	// index only when a formula first needs it.
	private key(name: string) {
		if (!this.keys) {
			const next = this.writing;
			this.keys = next
				? new Map(next.keys.map((key, i) => [next.workbook.sheets[i]!.name.toLowerCase(), key]))
				: new Map(this.entries.map(({ key, name }) => [name.toLowerCase(), key]));
		}
		return this.keys.get(name);
	}

	write<T extends { f?: string }>(entry: T, raw: unknown) {
		if (!entry.f?.includes('!') || entry.f.length > 8192) return entry;
		if (isRecord(raw) && raw.tabs) {
			const before = this.read(raw);
			if (before !== raw && isRecord(before) && entry.f === before.f)
				return { ...entry, f: raw.f, tabs: raw.tabs };
		}
		const tabs = new Map<string, string>();
		for (const { prefix } of safeTokens(entry.f) ?? []) {
			if (!prefix || prefix.book !== undefined || prefix.sheet2 !== undefined) continue;
			const name = prefix.sheet.toLowerCase();
			const key = this.key(name);
			if (key) tabs.set(name, key);
		}
		return tabs.size ? { ...entry, tabs: [...tabs] } : entry;
	}

	read(raw: unknown): unknown {
		if (
			!isRecord(raw) ||
			!Array.isArray(raw.tabs) ||
			typeof raw.f !== 'string' ||
			raw.f.length > 8192
		)
			return raw;
		const { tabs, ...entry } = raw;
		// One key per distinct local sheet, bounded by the formula itself.
		if (!tabs.length || tabs.length * 3 > raw.f.length) return raw;
		this.names ??= new Map(this.entries.map(({ key, name }) => [key, name]));
		const aliases = new Map<string, string | undefined>();
		let changed = false;
		for (const ref of tabs) {
			if (!Array.isArray(ref) || ref.length !== 2) return raw;
			const [from, key] = ref;
			if (
				typeof from !== 'string' ||
				from.length > 31 ||
				sheetNameProblem(from) ||
				aliases.has(from) ||
				typeof key !== 'string' ||
				!key ||
				key.length > 128
			)
				return raw;
			const name = this.names.get(key);
			if (name && sheetNameProblem(name)) return raw;
			changed ||= name?.toLowerCase() !== from;
			aliases.set(from, name);
		}
		if (!changed) return entry;
		const tokens = safeTokens(raw.f);
		if (!tokens) return entry;
		let missing = false;
		for (const token of tokens) {
			const prefix = token.prefix;
			if (!prefix || prefix.book !== undefined || prefix.sheet2 !== undefined) continue;
			const from = prefix.sheet.toLowerCase();
			if (!aliases.has(from)) continue;
			const sheet = aliases.get(from);
			if (sheet?.toLowerCase() === from) continue;
			if (sheet)
				token.text = prefixText({ ...prefix, sheet }) + token.text.slice(prefix.text.length);
			else {
				missing = true;
				token.text = '#REF!';
			}
		}
		const f = joinTokens(tokens);
		if (!missing || 'n' in entry) return { ...entry, f };
		const { v: _value, t: _type, ...rest } = entry;
		return f === '#REF!' ? { ...rest, f, v: '#REF!', t: 'e' } : { ...rest, f };
	}
}
