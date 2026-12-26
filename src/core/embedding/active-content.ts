/**
 * What a host allows of the code and controls a document carries. It only ever narrows: no value
 * enables macros without the user's Enable Content, and the `disable-macros` attribute of an
 * editor overrides everything here. See `PRIVACY.md`.
 */

/**
 * Where the open file came from. `internet` treats it as Office treats a file with the Mark of
 * the Web: the message bar is red and has no Enable Content. `local`, or nothing, keeps the bar
 * that asks.
 */
export type FileOrigin = 'internet' | 'local';

/**
 * Whether ActiveX controls may run: never (`off`), as the user chose for this editor (`user`, the
 * default, which starts at Office's own default, disabled) or after asking for each document
 * (`prompt`).
 */
export type ActiveXPolicy = 'off' | 'user' | 'prompt';

/** The `customization.activeContent` section of every editor. Every field is optional. */
export interface ActiveContentCustomization {
	/** Read when the message bar is shown and before each run; `internet` ends a consent already given. */
	readonly fileOrigin?: FileOrigin | undefined;
	/**
	 * `false` keeps a button whose macro is in another workbook inert. Otherwise the spreadsheet
	 * editor asks before it opens that workbook, whose macros then need their own Enable Content.
	 */
	readonly linkedMacros?: boolean | undefined;
	/** No editor runs ActiveX controls yet: they are shown as pictures whatever this says. */
	readonly activeX?: ActiveXPolicy | undefined;
}

/** The section with its defaults applied, for one document. */
export interface ResolvedActiveContent {
	/** `prompt`: the user may enable macros. `blocked`: the red bar. `off`: no macro interface. */
	readonly macros: 'prompt' | 'blocked' | 'off';
	readonly linkedMacros: boolean;
	readonly activeX: ActiveXPolicy;
}

/** A value outside the documented ones (a typing error in plain JavaScript) is the strict one. */
export function resolveActiveContent(
	input?: ActiveContentCustomization | null,
	macrosDisabled = false,
): ResolvedActiveContent {
	const { fileOrigin, linkedMacros, activeX } = input ?? {};
	const macros = macrosDisabled
		? 'off'
		: fileOrigin === undefined || fileOrigin === null || fileOrigin === 'local'
			? 'prompt'
			: 'blocked';
	if (macros !== 'prompt') return { macros, linkedMacros: false, activeX: 'off' };
	return {
		macros,
		linkedMacros: linkedMacros === undefined || linkedMacros === null || linkedMacros === true,
		activeX:
			activeX === undefined || activeX === null
				? 'user'
				: activeX === 'user' || activeX === 'prompt'
					? activeX
					: 'off',
	};
}
