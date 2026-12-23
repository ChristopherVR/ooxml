/**
 * The ribbon slice of `resolveCustomization`: splits `ribbon.hiddenTabs` and
 * `ribbon.hiddenButtons` into the legacy toolbar-action ids every binding's
 * tab bar already gates on, the contextual tabs, and the catalogued groups and
 * controls the shared ribbon stylesheet hides.
 *
 * Two ribbon controls are also legacy toolbar buttons (`mergeShapes`,
 * `crop`); naming either spelling hides both, so a host does not need to know
 * which one a binding happens to check. `crop` (or `home.arrange.crop`) also
 * hides the second crop entry point, Picture Format > Size > Crop; naming
 * `pictureFormat.size.crop` hides only that one.
 *
 * @module render/customization/customization-resolve-ribbon
 */
import { RIBBON_CONTEXTUAL_TABS } from '../toolbar-actions';
import type { RibbonContextualTabId, ToolbarActionId } from '../toolbar-actions';
import type { RibbonCustomization } from './customization-types';
import type { RibbonControlId, RibbonGroupId } from './ribbon-control-ids';
import type { RibbonControlRenderer, RibbonControlRenderers } from './ribbon-control-regions-types';
import {
	emptyRibbonTabs,
	isRibbonControlId,
	isRibbonControlVisible,
	isRibbonGroupId,
} from './ribbon-control-visibility';

/**
 * Legacy toolbar-button ids that are also catalogued ribbon controls: the
 * control the button has always named, then any further controls the button
 * also hides.
 */
const BUTTON_CONTROL_ALIASES: ReadonlyArray<
	readonly [ToolbarActionId, RibbonControlId, ...RibbonControlId[]]
> = [
	['mergeShapes', 'home.arrange.mergeShapes'],
	['crop', 'home.arrange.crop', 'pictureFormat.size.crop'],
];

const CONTEXTUAL_TAB_IDS: ReadonlySet<string> = new Set(RIBBON_CONTEXTUAL_TABS.map((t) => t.id));

export interface ResolvedRibbonCustomization {
	actions: Set<ToolbarActionId>;
	contextualTabs: Set<RibbonContextualTabId>;
	groups: Set<RibbonGroupId>;
	controls: Set<RibbonControlId>;
}

/** Split a host's ribbon customisation into the sets the render sites read. */
export function resolveRibbonCustomization(
	ribbon: RibbonCustomization | undefined,
): ResolvedRibbonCustomization {
	const actions = new Set<ToolbarActionId>();
	const contextualTabs = new Set<RibbonContextualTabId>();
	const groups = new Set<RibbonGroupId>();
	const controls = new Set<RibbonControlId>();
	for (const tab of ribbon?.hiddenTabs ?? []) {
		if (CONTEXTUAL_TAB_IDS.has(tab)) {
			contextualTabs.add(tab as RibbonContextualTabId);
		} else {
			actions.add(tab as ToolbarActionId);
		}
	}
	for (const group of ribbon?.hiddenGroups ?? []) {
		if (isRibbonGroupId(group)) {
			groups.add(group);
		}
	}
	for (const button of ribbon?.hiddenButtons ?? []) {
		if (isRibbonControlId(button)) {
			controls.add(button);
		} else {
			actions.add(button as ToolbarActionId);
		}
	}
	for (const [action, control, ...also] of BUTTON_CONTROL_ALIASES) {
		if (actions.has(action)) {
			controls.add(control);
			for (const extra of also) {
				controls.add(extra);
			}
		} else if (controls.has(control)) {
			actions.add(action);
		}
	}
	return { actions, contextualTabs, groups, controls };
}

/**
 * Hides the tabs that `ribbon` leaves without a command, as Word and Excel do. Call it once every
 * rule that hides a group or control has run. The Record tab goes alone: its id also names the
 * Record button beside the tabs, which the host did not hide.
 */
export function hideEmptyRibbonTabs(ribbon: ResolvedRibbonCustomization): void {
	const hidden = { hiddenRibbonControls: ribbon.controls, hiddenRibbonGroups: ribbon.groups };
	for (const tab of emptyRibbonTabs(hidden)) {
		if (CONTEXTUAL_TAB_IDS.has(tab)) {
			ribbon.contextualTabs.add(tab as RibbonContextualTabId);
		} else {
			ribbon.actions.add(tab === 'record' ? 'recordTab' : (tab as ToolbarActionId));
		}
	}
}

/** The replaced controls that still show; `hidden` holds everything the host's rules hid. */
export function resolveRibbonControls(
	renderers: RibbonControlRenderers | undefined,
	hidden: ResolvedRibbonCustomization,
): Map<RibbonControlId, RibbonControlRenderer> {
	const controls = new Map<RibbonControlId, RibbonControlRenderer>();
	const resolved = { hiddenRibbonControls: hidden.controls, hiddenRibbonGroups: hidden.groups };
	for (const [id, renderer] of Object.entries(renderers ?? {})) {
		if (renderer && isRibbonControlId(id) && isRibbonControlVisible(resolved, id)) {
			controls.set(id, renderer);
		}
	}
	return controls;
}
