import {
	FORMAT_SECTION_ATTRIBUTE,
	formatSectionOpen,
	resolveFormatCategory,
	resolveFormatSections,
	revealFormatSection,
} from 'ooxml-ui/pptx';
import type { FormatSectionView, FormatSelectionCategory } from 'ooxml-ui/pptx';
import {
	formatMixedFieldPatch,
	formatMixedProps,
} from 'ooxml-ui/pptx/render/inspector/format-mixed-fields';
import type { FormatMixedHost } from 'ooxml-ui/pptx/render/inspector/format-mixed-fields';
import type { PptxElement } from 'pptx-viewer-core';
import React, { useEffect, useLayoutEffect, useMemo, useRef } from 'react';

import { useController } from '../../hooks/useController';
import { useTranslation } from '../../i18n/use-translation';
import { useViewerCustomizationContext } from '../viewer-customization-context';
import { useFormatPane } from './format-pane-context';
import { FormatSelectionContext } from './format-selection-context';

type SectionHost = HTMLElement & FormatMixedHost & { label: string; open: boolean };

interface FormatSectionProps {
	view: FormatSectionView;
	open: boolean;
	mixed: FormatMixedHost;
	onToggle: (open: boolean) => void;
	onApplyMixed: (fieldId: string) => void;
	children: React.ReactNode;
}

/** One `<pptx-ui-format-section>`, its properties set natively (React 18 and 19 alike). */
function FormatSection({
	view,
	open,
	mixed,
	onToggle,
	onApplyMixed,
	children,
}: FormatSectionProps): React.ReactElement {
	const { t } = useTranslation();
	const ref = useRef<SectionHost>(null);
	const label = t(view.labelKey);
	useLayoutEffect(() => {
		const host = ref.current;
		if (host) {
			host.label = label;
			host.open = open;
			Object.assign(host, mixed);
		}
	}, [label, open, mixed]);
	const latest = useRef({ onToggle, onApplyMixed });
	latest.current = { onToggle, onApplyMixed };
	useEffect(() => {
		const host = ref.current;
		if (!host) {
			return;
		}
		const toggled = (event: Event) =>
			latest.current.onToggle((event as CustomEvent<{ open: boolean }>).detail.open);
		const applied = (event: Event) =>
			latest.current.onApplyMixed((event as CustomEvent<{ id: string }>).detail.id);
		host.addEventListener('office-section-toggle', toggled);
		host.addEventListener('office-mixed-apply', applied);
		return () => {
			host.removeEventListener('office-section-toggle', toggled);
			host.removeEventListener('office-mixed-apply', applied);
		};
	}, []);
	return (
		<pptx-ui-format-section ref={ref} {...{ [FORMAT_SECTION_ATTRIBUTE]: view.id }}>
			{children}
		</pptx-ui-format-section>
	);
}

interface FormatSectionsProps {
	/** The selection (empty for the slide). */
	elements: readonly PptxElement[];
	/** The body of one section: the binding's existing panels for it. */
	renderSection: (view: FormatSectionView, category: FormatSelectionCategory) => React.ReactNode;
	/** Applies the primary element's value of a mixed field to the selection. */
	onUpdateElement?: (patch: Partial<PptxElement>) => void;
}

/**
 * The Properties tab as a Format pane: the shared section list for the
 * selection, each section's open state in the viewer's Format pane
 * controller, and launch requests revealed once rendered.
 */
export function FormatSections({
	elements,
	renderSection,
	onUpdateElement,
}: FormatSectionsProps): React.ReactElement {
	const { t } = useTranslation();
	const pane = useFormatPane();
	const state = useController(pane);
	const order = useViewerCustomizationContext().formatSectionOrder;
	const views = useMemo(() => resolveFormatSections(elements, { order }), [elements, order]);
	const mixed = useMemo(
		() => new Map(views.map((view) => [view.id, formatMixedProps(elements, view.id, t)])),
		[elements, views, t],
	);
	const category = resolveFormatCategory(elements);
	const ref = useRef<HTMLDivElement>(null);

	useLayoutEffect(() => {
		const changed = pane.noteCategory(category);
		const reveal = pane.takeRequest(category, views);
		const root = ref.current;
		if (!root) {
			return;
		}
		if (reveal) {
			// One frame for the section to open and lay out before it is scrolled to.
			requestAnimationFrame(() => revealFormatSection(root, reveal.section, reveal));
		} else if (changed) {
			const scroller = root.closest<HTMLElement>('[data-pptx-chrome="inspector-body"]');
			if (scroller) {
				scroller.scrollTop = 0;
			}
		}
	}, [pane, category, views, state.request]);

	return (
		<div
			ref={ref}
			data-pptx-format-sections={category}
			aria-label={t('pptx.formatPane.sections')}
			role='group'
			className='flex flex-col'
		>
			{views.map((view) => (
				<FormatSection
					key={view.id}
					view={view}
					open={formatSectionOpen(state, category, view)}
					mixed={mixed.get(view.id)!}
					onToggle={(open) => pane.setOpen(category, view.id, open)}
					onApplyMixed={(fieldId) => {
						const patch = formatMixedFieldPatch(elements, view.id, fieldId);
						if (patch) {
							onUpdateElement?.(patch);
						}
					}}
				>
					<FormatSelectionContext.Provider value={elements}>
						{renderSection(view, category)}
					</FormatSelectionContext.Provider>
				</FormatSection>
			))}
		</div>
	);
}
