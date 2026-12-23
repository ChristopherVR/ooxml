import { controlStyles, flag } from '../base';
import { definer, present } from '../registry';
import { OfficeUiCheckable } from './checkable';
import css from './checkbox.css?raw';

/**
 * `<office-ui-checkbox checked indeterminate disabled value aria-label>`. An `indeterminate` one,
 * like a native one, stands for several values: it shows a dash whatever `checked` says, and a
 * click or Space ends that.
 */
export class OfficeUiCheckbox extends OfficeUiCheckable {
	static override styles = controlStyles(css);
	static override properties = { ...OfficeUiCheckable.properties, indeterminate: flag };
	declare indeterminate: boolean;
	protected readonly semantics = 'checkbox';

	constructor() {
		super();
		this.indeterminate = false;
	}

	override formResetCallback(): void {
		super.formResetCallback();
		this.indeterminate = false;
	}

	protected override toggle(): void {
		this.indeterminate = false;
		super.toggle();
	}

	protected override willUpdate(): void {
		super.willUpdate();
		if (present(this.indeterminate)) this.setAttribute('aria-checked', 'mixed');
	}

	protected override render() {
		return this.renderCheck();
	}
}

export const defineCheckbox = definer('office-ui-checkbox', () => OfficeUiCheckbox);
