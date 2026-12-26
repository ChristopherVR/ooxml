import { html } from 'lit';
import { repeat } from 'lit/directives/repeat.js';

import { controlStyles, flag, OfficeElement } from '../../base';
import { definer, present } from '../../registry';
import {
	NATIVE_BEHAVIOR_ATTRIBUTE_FIELDS,
	type NativeBehaviorAttributesState,
} from '../render/animation-behavior-attributes';
import { animationsLabel, type RibbonAnimationsViewState } from '../render/ribbon-animations-state';
import { animationPaneFor } from './animation-pane-scope';
import { definePptxSelect } from './office-aliases';
import type { PptxUiSelectElement } from './select-value';
import css from './animation-effect-rows.css?raw';

/** Individual selectable effects inside a click-group row in the pane. */
class AnimationEffectRows extends OfficeElement {
	static override properties = {
		groupOrder: { type: Number, attribute: 'group-order', reflect: true },
		all: flag,
	};
	static override styles = controlStyles(css);
	declare groupOrder: number | null | undefined;
	declare all: boolean | '' | undefined;

	private controller: ReturnType<typeof animationPaneFor>;
	private unsubscribe?: () => void;

	override connectedCallback() {
		this.controller = animationPaneFor(this);
		this.unsubscribe = this.controller?.subscribe(() => this.requestUpdate());
		super.connectedCallback();
	}

	override disconnectedCallback() {
		this.unsubscribe?.();
		this.unsubscribe = undefined;
		this.controller = undefined;
		super.disconnectedCallback();
	}

	private renderBehaviorAttributes(
		context: RibbonAnimationsViewState,
		attrs: NativeBehaviorAttributesState,
	) {
		const groupLabel = animationsLabel(
			context,
			'pptx.animation.behavior.title',
			'Behavior attributes',
		);
		return html`
			<div
				class="behavior-attrs"
				role="group"
				aria-label=${groupLabel}
				data-native-behavior-attributes
			>
				${NATIVE_BEHAVIOR_ATTRIBUTE_FIELDS.map((spec) => {
					const label = animationsLabel(context, spec.labelKey, spec.fallbackLabel);
					const current = attrs[spec.field];
					return html`
						<label class="behavior-field">
							<span>${label}</span>
							<pptx-ui-select
								aria-label=${label}
								data-behavior-attr=${spec.field}
								.disabled=${!context.editable}
								.value=${current}
								@change=${(event: Event) => {
									const target = event.currentTarget as PptxUiSelectElement;
									this.controller?.editBehaviorAttribute(spec.field, target.value);
								}}
							>
								${spec.options.map(
									(option) => html`
										<option value=${option.value}>
											${animationsLabel(context, option.labelKey, option.fallbackLabel)}
										</option>
									`,
								)}
							</pptx-ui-select>
						</label>
					`;
				})}
			</div>
		`;
	}

	override render() {
		const snapshot = this.controller?.getSnapshot();
		const clickOrder = this.groupOrder ?? undefined;
		const all = present(this.all);
		if (!snapshot || (all && (!snapshot.context?.paneOpen || snapshot.context.hasSelection))) {
			return html`<slot></slot>`;
		}
		const rows = all ? snapshot.rows : snapshot.rows.filter((row) => row.clickOrder === clickOrder);
		if (!rows.length) return html`<slot></slot>`;
		const heading =
			all && snapshot.context
				? html`<h3>${animationsLabel(snapshot.context, 'pptx.animation.timeline', 'Timeline')}</h3>`
				: null;
		return html`${heading}${repeat(
			rows,
			(row) => row.nodeId,
			(row) => {
				const selected = snapshot.nodeId === row.nodeId;
				return html`
					<button
						type="button"
						data-native-effect-id=${row.nodeId}
						aria-pressed=${String(selected)}
						@click=${() => this.controller?.select(row.nodeId)}
						>${row.label}</button
					>
					${
						selected && snapshot.behaviorAttributes && snapshot.context
							? this.renderBehaviorAttributes(snapshot.context, snapshot.behaviorAttributes)
							: null
					}
				`;
			},
		)}`;
	}
}

const defineRows = definer('pptx-ui-animation-effect-rows', () => AnimationEffectRows);

export function definePptxAnimationEffectRows(registry: CustomElementRegistry): void {
	definePptxSelect(registry);
	defineRows(registry);
}
