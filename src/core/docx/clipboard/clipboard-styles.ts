import { editStyleCatalogs, type StyleCatalogs } from '../edit-styles';
import { cssRunFormat } from '../mail-merge/html-format';
import type { ParagraphFormatting, RunFormatting } from '../model';
import { signedTwips, twips } from '../units';
import { cssPoints, cssTwips, firstFontFamily } from './css';
import { wordRunStyle } from './word-runs';
import { styleIdForName, type WordStyleKind } from './word-styles';

type Declarations = ReadonlyMap<string, string>;

function runFormatting(css: Declarations): RunFormatting {
	const run = wordRunStyle(css);
	const result: RunFormatting = { ...cssRunFormat(run.css), ...run.props };
	const family = firstFontFamily(css.get('font-family') ?? css.get('mso-ascii-font-family'));
	if (family && family.length <= 128) result.fontFamily = family;
	const size = cssPoints(css.get('font-size'));
	if (size && size >= 1 && size <= 1638) result.fontSize = Math.round(size * 2) / 2;
	if (run.dropStrike) delete result.strike;
	if (run.props.underlineStyle) result.underline = true;
	return result;
}

function length(value: string | undefined): number | undefined {
	const n = cssTwips(value);
	return n !== undefined && Math.abs(n) <= 31680 ? n : undefined;
}

function paragraphFormatting(css: Declarations, name: string): ParagraphFormatting {
	const result: ParagraphFormatting = {};
	const align = css.get('text-align')?.toLowerCase();
	if (align === 'left' || align === 'center' || align === 'right' || align === 'justify')
		result.align = align;
	const direction = css.get('direction');
	if (direction === 'rtl' || direction === 'ltr') result.direction = direction;
	const margin = css.get('margin')?.trim().split(/\s+/) ?? [];
	const [top, right = top, bottom = top, left = right] = margin;
	const before = length(css.get('margin-top') ?? top);
	const after = length(css.get('margin-bottom') ?? bottom);
	const start = length(css.get('margin-left') ?? left);
	const end = length(css.get('margin-right') ?? right);
	if (before !== undefined && before >= 0) result.spacingBeforeTwips = twips(before);
	if (after !== undefined && after >= 0) result.spacingAfterTwips = twips(after);
	if (start !== undefined) result.indentLeftTwips = signedTwips(start);
	if (end !== undefined) result.indentRightTwips = signedTwips(end);
	const indent = length(css.get('text-indent'));
	if (indent !== undefined) {
		if (indent < 0) result.hangingTwips = twips(-indent);
		else result.firstLineTwips = twips(indent);
	}
	const height = css.get('line-height');
	const fixed = length(height);
	const percentage = /^(\d+(?:\.\d+)?)%$/.exec(height ?? '');
	if (fixed && fixed > 0) {
		result.lineSpacingTwips = signedTwips(fixed);
		result.lineSpacingRule = css.get('mso-line-height-rule') === 'exactly' ? 'exact' : 'atLeast';
	} else if (percentage && Number(percentage[1]) <= 1000) {
		result.lineSpacingTwips = signedTwips(Math.round(Number(percentage[1]) * 2.4));
		result.lineSpacingRule = 'auto';
	}
	if (css.get('page-break-after') === 'avoid') result.keepNext = true;
	if (css.get('page-break-inside') === 'avoid') result.keepLines = true;
	if (css.get('page-break-before') === 'always') result.pageBreakBefore = true;
	const level = Number(css.get('mso-outline-level') ?? /^heading ([1-9])$/i.exec(name)?.[1]);
	if (Number.isInteger(level) && level >= 1 && level <= 9) result.outlineLevel = level - 1;
	return result;
}

/** Resolve names once per paste. The caller commits the new catalogs with the inserted content. */
export class WordPasteStyles {
	readonly created = new Set<string>();
	/** The created style that a created one is based on. */
	readonly needed = new Map<string, string>();
	private readonly resolved = new Map<string, string | undefined>();

	constructor(
		public catalogs: StyleCatalogs,
		readonly canCreate: boolean,
	) {}

	insertedCatalogs(inserted: ReadonlySet<string>): StyleCatalogs | undefined {
		const used = new Set(inserted);
		// A set also visits what is added on the way.
		for (const id of used) if (this.needed.has(id)) used.add(this.needed.get(id)!);
		const discarded = [...this.created].filter((id) => !used.has(id));
		if (discarded.length === this.created.size) return undefined;
		if (!discarded.length) return this.catalogs;
		const kept = <T>(styles: Record<string, T>) => {
			const copy = { ...styles };
			for (const id of discarded) delete copy[id];
			return copy;
		};
		const { paragraphStyles, characterStyles } = this.catalogs;
		return {
			...this.catalogs,
			...(paragraphStyles && {
				paragraphStyles: { ...paragraphStyles, styles: kept(paragraphStyles.styles) },
			}),
			...(characterStyles && {
				characterStyles: { ...characterStyles, styles: kept(characterStyles.styles) },
			}),
		};
	}

	resolve(kind: WordStyleKind, name: string, css?: Declarations): string | undefined {
		const key = `${kind}:${name.toLowerCase()}`;
		if (this.resolved.has(key)) return this.resolved.get(key);
		const styles =
			kind === 'paragraph'
				? this.catalogs.paragraphStyles?.styles
				: this.catalogs.characterStyles?.styles;
		const id = styleIdForName(styles, name);
		if (id && (kind === 'paragraph' || this.catalogs.characterStyles?.styles[id]?.type === kind)) {
			const match = styles?.[id]?.isDefault ? undefined : id;
			this.resolved.set(key, match);
			return match;
		}
		if (
			!this.canCreate ||
			!css ||
			this.created.size >= 64 ||
			name.length > 128 ||
			/^(normal|default paragraph font)$/i.test(name.trim())
		)
			return undefined;
		const run = runFormatting(css);
		const paragraph = kind === 'paragraph' ? paragraphFormatting(css, name) : {};
		if (!Object.keys(run).length && !Object.keys(paragraph).length) return undefined;
		const result = editStyleCatalogs(
			this.catalogs,
			kind === 'character'
				? { kind, name, runFormatting: run }
				: { kind, name, runFormatting: run, paragraphFormatting: paragraph },
		);
		if (!result) return undefined;
		this.catalogs = result.catalogs;
		this.created.add(result.id);
		this.resolved.set(key, result.id);
		return result.id;
	}
}
