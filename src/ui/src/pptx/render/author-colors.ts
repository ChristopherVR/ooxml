/**
 * Keep the colours of a slide in a forced colours mode (a Windows contrast theme).
 *
 * The browser replaces every colour of a page with the theme's few system
 * colours there. That is right for the editor's own controls and wrong for a
 * slide: its fills, text, tables, charts and diagrams are the author's content,
 * so a deck lost its shapes and a chart its series. PowerPoint keeps them and
 * adapts only its window.
 *
 * `forced-color-adjust` is inherited, so one declaration on the element that
 * paints a slide covers everything drawn in it. Both helpers every slide
 * surface spreads into its style carry it: `getSlideBackgroundStyle` (the
 * surface with the background) and `deviceStrokeStageStyle` (the scaled stage).
 * A surface that uses neither spreads {@link authorColorsStyle} itself.
 *
 * @module render/author-colors
 */

/** The style of an element that paints author content, in the camelCase React needs. */
export const authorColorsStyle = { forcedColorAdjust: 'none' } as const;
