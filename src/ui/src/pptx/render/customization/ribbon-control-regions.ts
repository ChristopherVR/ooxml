/**
 * Mounts the host's renderers beside the ribbon controls they replace. The
 * built-in control stays in the tree, hidden: its binding keeps updating it, so
 * the replacement can read its state and run its command.
 *
 * Loaded on demand by `ribbon-control-regions-mount.ts`.
 *
 * @module render/customization/ribbon-control-regions
 */
import { HostRegionHost } from '../../../embedding/region-host';
import { VIEWER_REGION_ATTRIBUTE } from './customization-regions';
import type { RibbonControlId } from './ribbon-control-ids';
import { RIBBON_CONTROL_REPLACED_ATTR } from './ribbon-control-regions-types';
import type {
	RibbonControlRegionBase,
	RibbonControlRegionContext,
	RibbonControlRenderer,
} from './ribbon-control-regions-types';
import { RIBBON_CONTROL_ATTR } from './ribbon-control-visibility';

const CONTAINER_ATTR = 'data-pptx-control-region';
const STATE_ATTRIBUTES = ['disabled', 'pressed', 'aria-disabled', 'aria-pressed', 'aria-haspopup'];
const BUTTON = 'button, [role="button"]';

interface Entry {
	id: RibbonControlId;
	container: HTMLElement;
	host: HostRegionHost<RibbonControlRegionContext>;
	/** The host's renderer, and it as mounted: with a note of whether it threw. */
	renderer?: RibbonControlRenderer | undefined;
	mount?: RibbonControlRenderer;
	failed?: boolean;
	/** Follows the built-in's own state, inside its shadow root too. */
	state: MutationObserver;
}

export interface AttachedRibbonControls {
	update(
		controls: ReadonlyMap<RibbonControlId, RibbonControlRenderer>,
		base: RibbonControlRegionBase,
	): void;
	destroy(): void;
}

/** The button a control is made of, and the root it is drawn in. */
function commandOf(builtIn: Element): { button: Element | undefined; root: Element | ShadowRoot } {
	for (const element of [builtIn, ...builtIn.querySelectorAll('*')]) {
		if (element.matches(BUTTON)) {
			return { button: element, root: builtIn };
		}
		const button = element.shadowRoot?.querySelector(BUTTON);
		if (element.shadowRoot && button) {
			return { button, root: element.shadowRoot };
		}
	}
	return { button: undefined, root: builtIn.shadowRoot ?? builtIn };
}

/** Also while the viewer holds the control or a group around it, as during a deck's load. */
const isDisabled = (builtIn: Element, button: Element | undefined): boolean =>
	!button ||
	button.matches(':disabled, [aria-disabled="true"]') ||
	builtIn.closest('[inert]') !== null;

function run(builtIn: Element): boolean {
	const { button } = commandOf(builtIn);
	const popup = button?.getAttribute('aria-haspopup');
	if (!button || isDisabled(builtIn, button) || (popup && popup !== 'false')) {
		return false;
	}
	(button as HTMLElement).click();
	return true;
}

/** `renderer` in the form to mount, the same one for as long as the renderer stays the same. */
function mountOf(entry: Entry, renderer: RibbonControlRenderer): RibbonControlRenderer {
	if (typeof renderer !== 'function') {
		entry.renderer = undefined;
		return renderer;
	}
	if (!entry.mount || entry.renderer !== renderer) {
		entry.renderer = renderer;
		entry.failed = false;
		entry.mount = (container, context) => {
			try {
				return renderer(container, context);
			} catch (error) {
				entry.failed = true;
				throw error;
			}
		};
	}
	return entry.mount;
}

/** Follow the ribbon under `root` until destroyed. */
export function attachRibbonControlRegions(root: HTMLElement): AttachedRibbonControls {
	const entries = new Map<Element, Entry>();
	let controls: ReadonlyMap<RibbonControlId, RibbonControlRenderer> = new Map();
	let base: RibbonControlRegionBase | undefined;

	function release(builtIn: Element, entry: Entry): void {
		entries.delete(builtIn);
		entry.state.disconnect();
		entry.host.destroy();
		entry.container.remove();
		builtIn.removeAttribute(RIBBON_CONTROL_REPLACED_ATTR);
	}

	function render(builtIn: Element, entry: Entry): void {
		const renderer = controls.get(entry.id);
		if (!renderer || !base) {
			return;
		}
		const { button } = commandOf(builtIn);
		entry.host.render(mountOf(entry, renderer), {
			...base,
			region: `ribbon.${entry.id}`,
			disabled: isDisabled(builtIn, button),
			pressed: button?.getAttribute('aria-pressed') === 'true',
			run: () => run(builtIn),
		});
		// A renderer that threw leaves nothing to click: the built-in comes back.
		const failed =
			typeof renderer === 'function'
				? entry.failed === true
				: entry.container.childElementCount === 0;
		builtIn.toggleAttribute(RIBBON_CONTROL_REPLACED_ATTR, !failed);
		if (failed) {
			entry.container.replaceChildren();
		}
	}

	function create(builtIn: Element, id: RibbonControlId): Entry {
		const container = root.ownerDocument.createElement('span');
		container.setAttribute(CONTAINER_ATTR, '');
		container.style.cssText = 'display:inline-flex;align-items:center';
		if (builtIn.slot) {
			container.slot = builtIn.slot;
		}
		const entry: Entry = {
			id,
			container,
			host: new HostRegionHost<RibbonControlRegionContext>(container, {
				attribute: VIEWER_REGION_ATTRIBUTE,
				callbackKeys: ['run'],
				label: '[pptx-viewer]',
			}),
			state: new MutationObserver(() => render(builtIn, entry)),
		};
		entry.state.observe(commandOf(builtIn).root, {
			attributes: true,
			attributeFilter: STATE_ATTRIBUTES,
			childList: true,
			subtree: true,
		});
		entries.set(builtIn, entry);
		return entry;
	}

	function sync(): void {
		for (const [builtIn, entry] of entries) {
			const id = builtIn.getAttribute(RIBBON_CONTROL_ATTR);
			if (!root.contains(builtIn) || id !== entry.id || !controls.has(entry.id)) {
				release(builtIn, entry);
			}
		}
		for (const id of controls.keys()) {
			for (const builtIn of root.querySelectorAll(`[${RIBBON_CONTROL_ATTR}="${id}"]`)) {
				// A host may tag its own markup with the id it replaces.
				if (builtIn.closest(`[${CONTAINER_ATTR}]`)) {
					continue;
				}
				const entry = entries.get(builtIn) ?? create(builtIn, id);
				if (builtIn.nextSibling !== entry.container) {
					builtIn.after(entry.container);
				}
				render(builtIn, entry);
			}
		}
	}

	/** Slides change under the same root all the time, so only ribbon changes cause a sync. */
	function concernsRibbon(record: MutationRecord): boolean {
		return (
			record.type === 'attributes' ||
			[...record.addedNodes, ...record.removedNodes].some(
				(node) =>
					node instanceof Element &&
					(node.matches(`[${RIBBON_CONTROL_ATTR}], [${CONTAINER_ATTR}]`) ||
						node.querySelector(`[${RIBBON_CONTROL_ATTR}]`) !== null),
			)
		);
	}

	const observer = new MutationObserver((records) => {
		if (records.some(concernsRibbon)) {
			sync();
		}
	});
	observer.observe(root, {
		attributes: true,
		attributeFilter: [RIBBON_CONTROL_ATTR, 'inert'],
		childList: true,
		subtree: true,
	});

	return {
		update(nextControls, nextBase) {
			controls = nextControls;
			base = nextBase;
			sync();
		},
		destroy() {
			observer.disconnect();
			for (const [builtIn, entry] of entries) {
				release(builtIn, entry);
			}
		},
	};
}
