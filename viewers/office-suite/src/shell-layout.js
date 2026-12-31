/** Widths at or below this collapse the document actions into a More menu. */
export const NARROW_WIDTH = 640;
/** Heights at or below this (phone landscape) let the shell chrome fold away. */
export const SHORT_HEIGHT = 500;
/** Up to this width the full sidebar does not fit beside a document: it is always the rail. */
export const RAIL_WIDTH = 700;

/**
 * Decide how the shell chrome adapts to the visible viewport. Pure so the rules are testable;
 * `mountShell` maps the result onto `data-` attributes the stylesheet reads.
 *
 * - `narrow`: the actions bar becomes one More button.
 * - `drawer`: the app rail becomes an off-canvas drawer (not in a standalone product, which has no rail).
 * - `rail`: beside a document the sidebar shows its icons only, unless the profile keeps it open.
 * - `railToggle`: the sidebar offers the button that expands or collapses it.
 * - `hideTabs`: the brand can replace Home for a lone phone document unless Home restores a
 *   collection or search.
 * - `collapsible`: short editor views may fold the title bar, tabs and actions behind a toggle.
 * - `collapsed`: that fold is currently applied.
 */
export function shellLayout({
	width,
	height,
	view,
	documents,
	teamsOpen,
	chatOpen,
	libraryContext,
	expanded,
	sidebarOpen = false,
	standalone,
}) {
	const narrow = width <= NARROW_WIDTH;
	const short = height <= SHORT_HEIGHT;
	const editing = view === 'editor';
	const collapsible = short && editing;
	const beside = editing && !narrow && !standalone;
	return {
		narrow,
		drawer: narrow && !standalone,
		rail: beside && (width <= RAIL_WIDTH || !sidebarOpen),
		railToggle: beside && width > RAIL_WIDTH,
		hideTabs: narrow && editing && documents === 1 && !teamsOpen && !chatOpen && !libraryContext,
		collapsible,
		collapsed: collapsible && !expanded,
	};
}
