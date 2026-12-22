import { loadForCommand, loadOnDemand } from '../on-demand-loader';
import { homeControlKey, homeLabel } from '../render';
import { requireSmartArtBuiltinLayouts } from '../render/smartart-builtin-layouts';
import type { RibbonHomeControlSpec, RibbonHomeViewState } from '../render';
import { addButtonContent, makeHomeButton, syncHomeButton } from './ribbon-home-button';
import type { HomeControl, HomeControlContext } from './ribbon-home-controls';

/**
 * A button whose picker dialog the element opens itself (Convert to SmartArt), loaded on first
 * use. The pick is requested as the control's `value`, like a gallery tile, so a host applies it
 * through `homeGalleryApply`.
 */
export function buildDialogControl(
	ctx: HomeControlContext,
	control: RibbonHomeControlSpec,
): HomeControl {
	const key = homeControlKey(control);
	let state: RibbonHomeViewState = { controls: {} };
	let open = false;
	let wanted = new AbortController();
	const notice = () => {
		const labelKey = state.controls[key]?.gallery?.descriptor?.noticeKey;
		return labelKey ? homeLabel(state, labelKey, labelKey) : '';
	};
	const pick = async () => {
		const code = await loadForCommand(
			async () => ({
				...(await loadOnDemand()),
				library: await requireSmartArtBuiltinLayouts(),
			}),
			{
				host: button,
				title: homeLabel(state, control.labelKey, 'Convert to SmartArt'),
				translate: (labelKey) => homeLabel(state, labelKey, labelKey),
				signal: wanted.signal,
			},
		);
		// The deck closed, or the ribbon went, while the code was loading.
		if (!code || !button.isConnected) return undefined;
		return code.pickSmartArtLayout(
			button.parentElement ?? ctx.doc.body,
			code.library,
			(label, fallback) => homeLabel(state, label, fallback),
			notice(),
		);
	};
	const button = makeHomeButton(ctx.doc, control, () => {
		if (open) return;
		open = true;
		wanted = new AbortController();
		button.setAttribute('aria-expanded', 'true');
		const closed = () => {
			open = false;
			button.setAttribute('aria-expanded', 'false');
		};
		void pick()
			.then((layoutId) => {
				if (layoutId && !button.disabled) {
					ctx.request({ id: control.id, value: layoutId });
				} else {
					button.focus();
				}
			})
			.finally(closed);
	});
	addButtonContent(ctx.doc, button, control);
	button.dataset.ribbonControl = control.id;
	button.setAttribute('aria-haspopup', 'dialog');
	button.setAttribute('aria-expanded', 'false');
	return {
		node: button,
		anchor: button,
		buttons: [[key, button]],
		sync(next) {
			state = next;
			const current = next.controls[key];
			const disabled =
				Boolean(current?.disabled) ||
				Boolean(current?.gallery?.disabled) ||
				Boolean(current?.gallery?.descriptor?.disabled);
			syncHomeButton(button, control, next, { ...current, disabled });
			if (disabled) wanted.abort();
		},
	};
}
