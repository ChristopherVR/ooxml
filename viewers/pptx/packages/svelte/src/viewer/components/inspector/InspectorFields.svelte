<script lang="ts" generics="T, P">
	/**
	 * InspectorFields: the Svelte binding's one generic field renderer. It draws
	 * any list of shared inspector section descriptors (a toggle per section,
	 * then a two-column grid of its fields); values, bounds, labels and patches
	 * all come from the descriptors, so this component only maps them onto
	 * markup. A colour field previews while its native picker is dragged
	 * (`onpreview`, no undo step) and commits once when the pick settles
	 * (`onpatch`, then `oncolorcommit` for the "Recent colours" list), through
	 * the shared `createInspectorColorFields`. `targetKey` names the element the target
	 * belongs to, so a field tells a new selection from a re-render of its drag, and
	 * `lookup` reads any element's target now, which a drag it left is put back on.
	 */
	import {
		createInspectorColorFields,
		inspectorFieldPatch,
		inspectorOptionLabel,
		inspectorTogglePatch,
		linkedContentUrl,
		mixedControlAttributes,
		resolveInspectorSections,
		selectionTarget,
	} from 'ooxml-ui/pptx';
	import type { InspectorFieldValue, InspectorSectionDescriptor } from 'ooxml-ui/pptx';
	import type { PptxElement } from 'pptx-viewer-core';

	import { useTranslator } from '../../../i18n/context';
	import { getLinkedContentGetter } from '../../state/linked-content';
	import { getFormatSelection } from '../../state/live-paragraphs';
	import { ownStyleValue } from '../../style';
	import { liveColorEvents } from './live-color';

	const {
		sections,
		target,
		read,
		onpatch,
		onpreview,
		oncolorcommit,
		targetKey = '',
		lookup = () => undefined,
		disabled = false,
	}: {
		sections: readonly InspectorSectionDescriptor<T, P>[];
		target: T;
		/** What the fields read on another selected element; a value they disagree on is left blank. */
		read?: (element: PptxElement) => T | undefined;
		onpatch: (patch: P) => void;
		/**
		 * A colour drag's live patch for the element `target` names (the selection, or one
		 * the drag has left): apply it without an undo step.
		 */
		onpreview?: (patch: P, target: string) => void;
		oncolorcommit?: (hex: string) => void;
		/** The identity of the element `target` belongs to (its id), for the colour fields. */
		targetKey?: string;
		/** What the descriptors read on element `key` now (none: a drag left is not put back). */
		lookup?: (key: string) => T | undefined;
		disabled?: boolean;
	} = $props();
	const t = useTranslator();

	const selection = getFormatSelection();
	const views = $derived(
		resolveInspectorSections(sections, selectionTarget(target, selection(), read)),
	);
	// A field preview draws the selected picture; a linked one only once this viewer allows it.
	const getLinkedContent = getLinkedContentGetter();

	function onField(sectionId: string, fieldId: string, raw: InspectorFieldValue): void {
		const patch = inspectorFieldPatch(sections, sectionId, fieldId, target, raw);
		if (patch !== undefined) {
			onpatch(patch);
		}
	}

	/** One live colour controller per colour field (shared `createInspectorColorFields`). */
	const colorInput = createInspectorColorFields<T, P>({
		sections: () => sections,
		target: () => target,
		targetKey: () => targetKey,
		lookup: (key) => lookup(key),
		preview: (patch, owner) => onpreview?.(patch, owner),
		commit: (patch) => onpatch(patch),
		remember: (hex) => oncolorcommit?.(hex),
	});

	function onToggle(sectionId: string, on: boolean): void {
		const patch = inspectorTogglePatch(sections, sectionId, target, on);
		if (patch !== undefined) {
			onpatch(patch);
		}
	}
</script>

<div class="pptx-svelte-fields">
	{#each views as section (section.id)}
		{#if section.toggleable}
			<!-- svelte-ignore a11y_label_has_associated_control -- form-associated custom element -->
			<label class="pptx-svelte-fields-toggle">
				<pptx-ui-checkbox
					data-testid={section.toggleTestId}
					checked={section.on && !section.mixed}
					indeterminate={section.mixed}
					{disabled}
					onchange={(e) => onToggle(section.id, e.currentTarget.checked)}
				></pptx-ui-checkbox>
				<span>{section.label ?? t(section.labelKey ?? '')}</span>
			</label>
		{:else if section.label || section.labelKey}
			<span class="pptx-svelte-fields-title">{section.label ?? t(section.labelKey ?? '')}</span>
		{/if}
		{#if section.fields.length}
			<div class="pptx-svelte-fields-grid" data-section={section.id}>
				{#each section.fields as field (field.id)}
					{#if field.control === 'gallery'}
						<div class="pptx-svelte-fields-gallery" role="group" aria-label={t(field.labelKey)}>
							<span>{t(field.labelKey)}</span>
							<div class="pptx-svelte-fields-gallery-grid" data-testid={field.testId}>
								{#each field.options ?? [] as option (option.value)}
									<button
										type="button"
										class:active={option.value === String(field.value)}
										{disabled}
										title={inspectorOptionLabel(option, t)}
										aria-label={inspectorOptionLabel(option, t)}
										aria-pressed={option.value === String(field.value)}
										data-value={option.value}
										onclick={() => onField(section.id, field.id, option.value)}
									>
										{#if linkedContentUrl(field.previewImage, getLinkedContent())}
											<img
												src={linkedContentUrl(field.previewImage, getLinkedContent())}
												alt=""
												style:filter={ownStyleValue(option.previewFilter)}
											/>
										{:else}
											<span
												class="swatch"
												style:filter={ownStyleValue(option.previewFilter)}
												style:background={ownStyleValue(option.previewBackground)}
											></span>
										{/if}
										<span class="caption">{inspectorOptionLabel(option, t)}</span>
									</button>
								{/each}
							</div>
						</div>
					{:else if field.control === 'checkbox'}
						<!-- svelte-ignore a11y_label_has_associated_control -- form-associated custom element -->
						<label class="pptx-svelte-fields-check">
							<pptx-ui-checkbox
								data-testid={field.testId}
								checked={Boolean(field.value)}
								indeterminate={field.mixed}
								{disabled}
								onchange={(e) => onField(section.id, field.id, e.currentTarget.checked)}
							></pptx-ui-checkbox>
							<span>{t(field.labelKey)}</span>
						</label>
					{:else}
						<!-- svelte-ignore a11y_label_has_associated_control -- form-associated custom element -->
						<label class:pptx-svelte-fields-wide={field.wide}>
							{t(field.labelKey)}
							{#if field.control === 'select'}
								<pptx-ui-select
									{...mixedControlAttributes(field.mixed, 'select', t('pptx.formatPane.mixed'))}
									data-testid={field.testId}
									aria-label={t(field.labelKey)}
									value={String(field.value)}
									{disabled}
									onchange={(e) => onField(section.id, field.id, e.currentTarget.value)}
								>
									{#each field.options ?? [] as option (option.value)}
										<option value={option.value}>{inspectorOptionLabel(option, t)}</option>
									{/each}
								</pptx-ui-select>
							{:else if field.control === 'color'}
								<input
									type="color"
									{...mixedControlAttributes(field.mixed, 'color', t('pptx.formatPane.mixed'))}
									data-testid={field.testId}
									aria-label={t(field.labelKey)}
									value={String(field.value)}
									{disabled}
									use:liveColorEvents={colorInput(section.id, field.id)}
								/>
							{:else if field.control === 'textarea'}
								<textarea
									rows="2"
									data-testid={field.testId}
									aria-label={t(field.labelKey)}
									placeholder={field.placeholderKey ? t(field.placeholderKey) : undefined}
									value={String(field.value)}
									{disabled}
									oninput={(e) => onField(section.id, field.id, e.currentTarget.value)}
								></textarea>
							{:else if field.control === 'text'}
								<input
									type="text"
									data-testid={field.testId}
									aria-label={t(field.labelKey)}
									placeholder={field.placeholderKey ? t(field.placeholderKey) : undefined}
									value={String(field.value)}
									{disabled}
									oninput={(e) => onField(section.id, field.id, e.currentTarget.value)}
								/>
							{:else if field.control === 'range'}
								<input
									type="range"
									{...mixedControlAttributes(field.mixed, 'range', t('pptx.formatPane.mixed'))}
									data-testid={field.testId}
									aria-label={t(field.labelKey)}
									min={field.min}
									max={field.max}
									step={field.step}
									value={Number(field.value)}
									{disabled}
									oninput={(e) => onField(section.id, field.id, e.currentTarget.value)}
								/>
							{:else}
								<input
									type="number"
									{...mixedControlAttributes(field.mixed, 'number', t('pptx.formatPane.mixed'))}
									data-testid={field.testId}
									aria-label={t(field.labelKey)}
									min={field.min}
									max={field.max}
									step={field.step}
									value={field.value === '' ? '' : Number(field.value)}
									{disabled}
									onchange={(e) => onField(section.id, field.id, e.currentTarget.value)}
								/>
							{/if}
						</label>
					{/if}
				{/each}
			</div>
		{/if}
	{/each}
</div>

<style>
	.pptx-svelte-fields {
		display: flex;
		flex-direction: column;
		gap: 4px;
		margin-top: 6px;
	}

	.pptx-svelte-fields-toggle {
		display: flex;
		align-items: center;
		gap: 6px;
		margin-top: 8px;
		cursor: pointer;
	}

	.pptx-svelte-fields-title {
		margin-top: 8px;
		font-weight: 600;
	}

	.pptx-svelte-fields-grid {
		display: grid;
		grid-template-columns: 1fr 1fr;
		gap: 6px;
		margin-left: 4px;
	}

	.pptx-svelte-fields-grid label {
		display: grid;
		gap: 3px;
		color: var(--pptx-muted-foreground, var(--office-muted-foreground, #6b7280));
		font-size: 10px;
	}

	.pptx-svelte-fields-grid .pptx-svelte-fields-wide {
		grid-column: 1 / -1;
	}

	.pptx-svelte-fields-gallery {
		grid-column: 1 / -1;
		display: grid;
		gap: 3px;
	}

	.pptx-svelte-fields-gallery-grid {
		display: grid;
		grid-template-columns: repeat(4, minmax(0, 1fr));
		gap: 4px;
	}

	.pptx-svelte-fields-gallery-grid button {
		display: flex;
		flex-direction: column;
		align-items: center;
		gap: 2px;
		padding: 2px;
		border: 1px solid var(--pptx-border, var(--office-border, #d1d5db));
		border-radius: 4px;
		background: none;
		color: inherit;
		cursor: pointer;
	}

	.pptx-svelte-fields-gallery-grid button.active {
		border-color: var(--pptx-primary, var(--office-accent, #2563eb));
	}

	.pptx-svelte-fields-gallery-grid img,
	.pptx-svelte-fields-gallery-grid .swatch {
		width: 100%;
		height: 32px;
		object-fit: cover;
		border-radius: 3px;
		background: var(--pptx-muted, var(--office-surface, #f3f4f6));
	}

	.pptx-svelte-fields-gallery-grid .caption {
		width: 100%;
		overflow: hidden;
		font-size: 9px;
		text-align: center;
		text-overflow: ellipsis;
		white-space: nowrap;
	}

	.pptx-svelte-fields-check {
		grid-column: 1 / -1;
		display: flex !important;
		flex-direction: row !important;
		align-items: center;
		gap: 6px;
	}

	.pptx-svelte-fields-grid textarea {
		box-sizing: border-box;
		width: 100%;
		padding: 4px 6px;
		border: 1px solid var(--pptx-border, var(--office-border, #d1d5db));
		border-radius: 5px;
		background: var(--pptx-background, var(--office-background, #ffffff));
		color: inherit;
		font: inherit;
		resize: vertical;
	}

	.pptx-svelte-fields-grid input {
		height: 26px;
		border: 1px solid var(--pptx-border, var(--office-border, #d1d5db));
		border-radius: 5px;
		background: var(--pptx-background, var(--office-background, #ffffff));
		color: inherit;
	}
</style>
