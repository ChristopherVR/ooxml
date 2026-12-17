import {
	normalizeVisioThemeMode,
	visioThemeColorVars,
	type VisioThemeColors,
	type VisioThemeMode,
} from 'ooxml-core/visio/ui';

/**
 * The host theme of one `<visio-viewer>`: `theme` scopes the shared `--office-*` tokens through
 * the host's own `data-office-theme`, and `themeColors` sets `--vv-*` overrides inline. Neither
 * touches the drawing, the page's theme or the viewer's mounted state.
 */
export class ViewerTheme {
	#mode: VisioThemeMode = 'auto';
	#colors: VisioThemeColors | null = null;
	#applied: readonly string[] = [];
	constructor(private readonly host: HTMLElement) {}

	get mode(): VisioThemeMode {
		return this.#mode;
	}
	set mode(value: VisioThemeMode | null | undefined) {
		const previous = this.#mode;
		this.#mode = normalizeVisioThemeMode(value);
		const { host } = this;
		// Reflected only when it differs, so the observed attribute never loops back here.
		if (this.#mode === 'auto') {
			if (host.hasAttribute('theme')) host.removeAttribute('theme');
		} else if (host.getAttribute('theme') !== this.#mode) host.setAttribute('theme', this.#mode);
		if (this.#mode !== 'auto') host.setAttribute('data-office-theme', this.#mode);
		// Remove only the scope this property set, never one the host put there itself.
		else if (previous !== 'auto' && host.getAttribute('data-office-theme') === previous)
			host.removeAttribute('data-office-theme');
	}

	get colors(): VisioThemeColors | null {
		return this.#colors;
	}
	set colors(value: VisioThemeColors | null | undefined) {
		this.#colors = value ? { ...value } : null;
		const style = this.host.style;
		if (!style) return;
		for (const name of this.#applied) style.removeProperty(name);
		const vars = visioThemeColorVars(this.#colors);
		for (const [name, css] of Object.entries(vars)) style.setProperty(name, css);
		this.#applied = Object.keys(vars);
	}
}

/** Whether `element` sits in a dark Office theme: its nearest scope, then the document's. */
export function inDarkOfficeTheme(element: Element): boolean {
	const scope = element.closest('[data-office-theme]');
	if (scope) return scope.getAttribute('data-office-theme') === 'dark';
	const root = element.ownerDocument.documentElement;
	return (root.dataset.officeTheme ?? root.dataset.theme) === 'dark';
}
