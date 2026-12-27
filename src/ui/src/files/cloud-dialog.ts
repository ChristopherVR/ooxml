import { html } from 'lit';
import { controlStyles } from '../base';
import { OfficeUiDialog } from '../dialog/dialog';
import { definer } from '../registry';
import css from './cloud-dialog.css?raw';

/** A cloud in a 24x24 box, drawn with a stroke: the mark of every storage dialog and view. */
export const CLOUD_MARK_PATH =
	'M7 18.5a4.5 4.5 0 0 1-.6-9 6 6 0 0 1 11.4 1.6A3.7 3.7 0 0 1 17.3 18.5z';

/**
 * `<office-ui-cloud-dialog>`: the frame every storage dialog shares (open from a link, browse, the
 * sign-in step of a demo). It is `<office-ui-dialog>` (heading, close button, Escape, backdrop,
 * focus kept inside and given back) with a cloud before its title and its actions, plain
 * `<button slot="footer">`s, in the shared button look (`class="primary"` for the main one).
 * `size="large"` gives a browser of files a fixed height to scroll in; on a phone it takes the
 * whole screen.
 */
export class OfficeUiCloudDialog extends OfficeUiDialog {
	static override styles = [...OfficeUiDialog.styles, ...controlStyles(css).slice(1)];
	static override properties = {
		...OfficeUiDialog.properties,
		size: { type: String, reflect: true },
	};
	declare size: 'large' | null;

	constructor() {
		super();
		this.size = null;
	}

	protected override get mark(): unknown {
		return html`<svg class="mark" viewBox="0 0 24 24" aria-hidden="true">
			<path d=${CLOUD_MARK_PATH}></path>
		</svg>`;
	}
}

export const defineCloudDialog = definer('office-ui-cloud-dialog', () => OfficeUiCloudDialog);
