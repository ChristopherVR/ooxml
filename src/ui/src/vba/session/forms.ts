import type { VbaProjectModel, VbaUserFormDesign } from 'ooxml-core/vba';
import {
	bindVbaUserForms,
	type VbaHostObjects,
	type VbaUserFormBinding,
	type VbaUserFormControl,
	type VbaUserFormState,
	type VbaRunModule,
	type VbaRunResult,
} from 'ooxml-core/vba/run';
import { keepsRows } from '../user-form-rows';
import type { FormAction, OfficeUiVbaUserForm } from '../user-form';

export type RunFormAction = (
	modal: boolean,
	run: () => Promise<VbaRunResult | undefined>,
) => Promise<void>;

/** One view per visible form instance. Hidden forms keep their state in the
 * binding. Pending input belongs only to the particular view that received it. */
class FormView {
	#element: OfficeUiVbaUserForm | undefined;
	binding!: VbaUserFormBinding;

	constructor(
		readonly host: Node,
		readonly design: VbaUserFormDesign,
		readonly locale: () => string,
		readonly run: RunFormAction,
	) {}

	show(state: VbaUserFormState) {
		if (!state.visible) {
			this.#element?.remove();
			this.#element = undefined;
			return;
		}
		const element = this.#element;
		if (element) {
			element.model = state;
			return;
		}
		const view = (this.host.ownerDocument ?? (this.host as Document)).createElement(
			'office-ui-vba-user-form',
		) as OfficeUiVbaUserForm;
		view.design = this.design;
		view.locale = this.locale();
		view.model = state;
		let tail = Promise.resolve();
		let pending = 0;
		view.action = (action: FormAction) => {
			if (pending >= 64 || view !== this.#element) return Promise.resolve();
			pending++;
			const rowsOf = (name: string) => view.model?.controls.find((c) => c.name === name)?.list;
			const seen = action.kind === 'act' ? rowsOf(action.name) : undefined;
			const run = () =>
				this.run(state.modal, async () => {
					if (this.#element !== view || !view.isConnected) return;
					const form = this.binding;
					if (action.kind === 'hide') return form.hide();
					const control = view.model?.controls.find((c) => c.name === action.name);
					if (!control?.visible || !control.enabled || !view.model?.enabled) return;
					// A choice made among rows the macro has replaced since means nothing now.
					if (action.action.kind === 'select' && !keepsRows(control.list, seen ?? [])) return;
					return form.act(action.name, action.action);
				});
			tail = tail.then(run, run).finally(() => {
				pending--;
			});
			return tail;
		};
		this.#element = view;
		this.host.appendChild(view);
	}
}

interface RunnableForm {
	readonly module: VbaRunModule;
	readonly design: VbaUserFormDesign;
	readonly controls: readonly VbaUserFormControl[];
}

/** Only complete, supported designs. An unavailable form remains a
 * regular unbound form module, so unrelated macro entry points still work. */
export function runnableForms(
	project: VbaProjectModel,
	modules: readonly VbaRunModule[],
): readonly RunnableForm[] {
	const forms: RunnableForm[] = [];
	let count = 0;
	for (const module of modules) {
		if (module.kind !== 'form') continue;
		const design = project.userForm(module.name);
		if (!design) continue;
		// The reader can inspect more controls than the editor can bind. Never
		// present an incomplete form or change a three-state value into false.
		const { controls } = design;
		if (
			!controls.every((c): c is typeof c & VbaUserFormControl => {
				switch (c.kind) {
					// The order in which a click passes the three states is not known.
					case 'CheckBox':
					case 'ToggleButton':
						return !c.tripleState && typeof c.value === 'boolean';
					case 'OptionButton':
						return typeof c.value === 'boolean';
					case 'TextBox':
						return !c.multiLine;
					default:
						return true;
				}
			})
		)
			continue;
		count += controls.length;
		if (forms.length === 32 || count > 512) return [];
		forms.push({ module, design, controls });
	}
	return forms;
}

export function bindForms(
	forms: readonly RunnableForm[],
	objects: VbaHostObjects,
	host: Node,
	locale: () => string,
	run: RunFormAction,
): Map<string, VbaUserFormBinding> {
	const views = forms.map(({ design }) => new FormView(host, design, locale, run));
	const bindings = bindVbaUserForms(
		objects,
		forms.map(({ module, design, controls }, index) => ({
			module,
			caption: design.caption,
			showModal: design.showModal,
			controls,
			allowModal: true,
			onChange: (state: VbaUserFormState) => views[index]!.show(state),
		})),
	);
	bindings.forEach((binding, index) => {
		views[index]!.binding = binding;
	});
	return new Map(bindings.map((binding) => [binding.module.name, binding]));
}
