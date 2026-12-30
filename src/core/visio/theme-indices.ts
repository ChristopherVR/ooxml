/** Visio's five scheme choices and the two variants a shape can inherit from its page. */
export const SCHEME_CELLS = [
	'ColorSchemeIndex',
	'EffectSchemeIndex',
	'ConnectorSchemeIndex',
	'FontSchemeIndex',
	'ThemeIndex',
] as const;
export const VARIANT_CELLS = ['VariationColorIndex', 'VariationStyleIndex'] as const;
export const THEME_CELLS = [...SCHEME_CELLS, ...VARIANT_CELLS] as const;
