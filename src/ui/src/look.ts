import { LOOK_TOKENS } from './look-tokens';

/**
 * The Office chrome's looks. `data-office-theme` picks the palette (light, dark, auto); the look,
 * `data-office-look` on the same scope, picks shape, elevation and density and never a colour.
 * The default look is today's flat chrome. `cards` floats the chrome regions (ribbon, thumbnail
 * rail, canvas, notes, side pane) as rounded, shadowed cards on a workspace background, with
 * rounder controls, pill switchers and a roomier Format pane.
 *
 * Elements in shadow roots cannot see the attribute, so the look reaches them through private
 * `--_office-look-*` properties declared on the look's scope. Each element reads one with its
 * default-look value as the fallback, so nothing changes outside the look, and the look never
 * redeclares a public token a host may have overridden. The Word, Excel and Visio editors live in
 * shadow roots and lay out their cards from the same properties; PowerPoint's light-DOM chrome
 * selects the attribute directly (`pptx/render/editor-chrome/cards-css.ts`).
 */
export const OFFICE_LOOK_ATTRIBUTE = 'data-office-look';

export const OFFICE_LOOKS = ['default', 'cards'] as const;
export type OfficeLook = (typeof OFFICE_LOOKS)[number];

/** The scopes the cards look applies to: its own, and every theme scope inside it. */
const CARDS_SCOPE =
	':where([data-office-look="cards"], [data-office-look="cards"] [data-office-theme])';

/**
 * The private properties the shared elements read under the cards look. Declared again on each
 * theme scope inside the look, so a dark scope nested in a light one gets its own shadows.
 */
export const CARDS_LOOK_PROPERTIES: Readonly<Record<string, string>> = {
	'--_office-look-menu-radius': 'var(--office-radius-toolbar, 12px)',
	'--_office-look-menu-shadow': `var(--office-shadow-card-strong, ${LOOK_TOKENS['--office-shadow-card-strong']})`,
	'--_office-look-pill': 'var(--office-radius-full, 999px)',
	// `currentColor` resolves where the property is used: a neutral tint of the text there.
	'--_office-look-pill-track': 'color-mix(in srgb, currentColor 9%, transparent)',
	'--_office-look-control-radius': 'var(--office-radius-control, 7px)',
	'--_office-look-heading-size': 'var(--office-font-size, 13px)',
	'--_office-look-heading-height': 'var(--office-pane-heading-height, 36px)',
};

/**
 * The layout of the cards: declared from 768px up, so a narrow window keeps the flat chrome with no
 * media query in the editors. `cards` is empty on purpose: `var(--_office-look-cards) <value>` is
 * that value under the look and invalid outside it, which is how an editor gives a card a colour
 * of its own palette and still falls back to exactly its default.
 */
export const CARDS_LAYOUT_PROPERTIES: Readonly<Record<string, string>> = {
	'--_office-look-cards': '',
	'--_office-look-gap': 'var(--office-workspace-gap, 12px)',
	'--_office-look-surface-radius': 'var(--office-radius-surface, 14px)',
	'--_office-look-toolbar-radius': 'var(--office-radius-toolbar, 12px)',
	'--_office-look-card-edge': '1px solid var(--office-card-border, transparent)',
	'--_office-look-card-shadow': `var(--office-shadow-card, ${LOOK_TOKENS['--office-shadow-card']})`,
	/** The edge as a shadow, for a drawing surface whose box must not lose a pixel to a border. */
	'--_office-look-canvas-shadow': `0 0 0 1px var(--office-card-border, transparent), var(--office-shadow-card, ${LOOK_TOKENS['--office-shadow-card']})`,
	/** Cards clip what they hold to their corners. */
	'--_office-look-clip': 'clip',
	/** Bars that lie on the workspace: no fill, no rule, the cards' own inset. */
	'--_office-look-clear': 'transparent',
	/** Cards clip an outline drawn outside the box they hold, so it is drawn inside. */
	'--_office-look-focus-inset': '-2px',
	'--_office-look-bar-inset': 'calc(var(--office-workspace-gap, 12px) + 2px)',
	/** Replaces a margin that the gap between the cards makes needless. */
	'--_office-look-flush': '0px',
	'--_office-look-status-gap': '4px',
	/** The width of a pane inside a card of its own. */
	'--_office-look-fill': '100%',
	'--_office-look-pane-width': 'var(--office-side-pane-width, 320px)',
};

/** Forced colours drop shadows, so the cards show their edge in the system's text colour. */
const FORCED_LAYOUT_PROPERTIES: Readonly<Record<string, string>> = {
	'--_office-look-card-edge': '1px solid CanvasText',
	'--_office-look-canvas-outline': '1px solid CanvasText',
};

const declarations = (properties: Readonly<Record<string, string>>): string =>
	Object.entries(properties)
		.map(([name, value]) => `\t${name}: ${value};`)
		.join('\n');

export const CARDS_LOOK_CSS = `${CARDS_SCOPE} {
${declarations(CARDS_LOOK_PROPERTIES)}
}
@media (min-width: 768px) {
${CARDS_SCOPE} {
${declarations(CARDS_LAYOUT_PROPERTIES)}
}
}
@media (min-width: 768px) and (forced-colors: active) {
${CARDS_SCOPE} {
${declarations(FORCED_LAYOUT_PROPERTIES)}
}
}
`;

/** The look a value names, `default` for anything else (a missing or unknown attribute). */
export function normalizeOfficeLook(value: unknown): OfficeLook {
	return value === 'cards' ? 'cards' : 'default';
}

/**
 * Set a scope's look. The default look removes the attribute, so the scope inherits whatever an
 * outer scope chose. Only the attribute changes: mounted editors keep their state.
 */
export function applyOfficeLook(element: Element, look: OfficeLook | undefined): void {
	if (normalizeOfficeLook(look) === 'default') element.removeAttribute(OFFICE_LOOK_ATTRIBUTE);
	else element.setAttribute(OFFICE_LOOK_ATTRIBUTE, 'cards');
}
