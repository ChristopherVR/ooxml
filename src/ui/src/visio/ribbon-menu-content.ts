/**
 * A ribbon menu's items are built the first time it opens. Home's Effects menu alone is ~660
 * nodes and Line ~310, so building every menu's items with the ribbon made each tab cost several
 * times what it shows. A menu keeps its trigger and its submenus (whose triggers take KeyTips)
 * and holds a comment where each item goes; the shared menu button's `office-menu-open` fills
 * them in just before it shows, and `visio-ribbon-menus-built` lets the viewer prepare the new
 * items as it prepared the ribbon (language, ScreenTip style, capabilities) and render its state
 * into them. Tell me builds every menu first, so it still lists every command.
 */

/** Dispatched (bubbling) from the ribbon's controls after menus got their items. */
export const RIBBON_MENUS_BUILT = 'visio-ribbon-menus-built';
export type RibbonMenusBuiltEvent = CustomEvent<{ menus: readonly HTMLElement[] }>;

/** The builders of each menu whose items are not built yet. */
const pending = new WeakMap<HTMLElement, (() => void)[]>();

function opened(event: Event): void {
	buildMenus([event.currentTarget as HTMLElement]);
}

/**
 * Builds `menus` that still wait for their items, then announces them from the first one (a
 * submenu's items wait for the submenu itself to open).
 */
function buildMenus(menus: readonly HTMLElement[]): void {
	const built: HTMLElement[] = [];
	for (const menu of menus) {
		const builders = pending.get(menu);
		if (!builders) continue;
		pending.delete(menu);
		menu.removeEventListener('office-menu-open', opened);
		for (const build of builders) build();
		built.push(menu);
	}
	built[0]?.dispatchEvent(
		new CustomEvent(RIBBON_MENUS_BUILT, { bubbles: true, detail: { menus: built } }),
	);
}

/** Runs `build` (which adds items to `menu`) the first time the menu opens. */
export function deferMenuContent(menu: HTMLElement, build: () => void): void {
	let builders = pending.get(menu);
	if (!builders) {
		builders = [];
		pending.set(menu, builders);
		menu.addEventListener('office-menu-open', opened);
	}
	builders.push(build);
}

/**
 * Where `create` will put an element in `menu` once it opens: a comment now, the element then,
 * so items keep their order among the submenus built at once.
 */
export function deferMenuItem(menu: HTMLElement, create: () => HTMLElement, first = false): void {
	const doc = menu.ownerDocument;
	const anchor = doc.createComment('');
	if (first) menu.prepend(anchor);
	else menu.append(anchor);
	deferMenuContent(menu, () => anchor.replaceWith(create()));
}

/** True while `menu` waits for its first opening to build its items. */
export const menuContentPending = (menu: Element): boolean => pending.has(menu as HTMLElement);

/**
 * Builds the items of every menu under `root` that has not opened yet, submenus included, for
 * what needs every command at once (Tell me).
 */
export function buildAllMenuContent(root: ParentNode): void {
	const waiting = () =>
		[...root.querySelectorAll<HTMLElement>('office-ui-menu-button')].filter((menu) =>
			pending.has(menu),
		);
	// Building a menu never adds a menu that waits (submenus are built with their parent), but a
	// host's code may: stop once a pass builds nothing new.
	for (let menus = waiting(); menus.length; menus = waiting()) buildMenus(menus);
}
