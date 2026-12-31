import {
	collectAccessibilityIssues,
	groupIssuesBySeverity,
	issueTrackKey,
	issueTypeLabel,
} from 'ooxml-ui/pptx';
import type { PptxSlide } from 'pptx-viewer-core';
import React, { useMemo } from 'react';

import { useTranslation } from '../i18n/use-translation';
import { cn } from '../utils';

/**
 * Props for the {@link AccessibilityPanel} component.
 */
interface AccessibilityPanelProps {
	/** Whether the panel is visible. */
	isOpen: boolean;
	/** The deck to check; the findings follow its edits while the panel is open. */
	slides: readonly PptxSlide[];
	/** Callback invoked when the user closes the panel. */
	onClose: () => void;
	/** Goes to the slide of a finding. */
	onSelectSlide: (slideIndex: number) => void;
	/** Whether reduced motion mode is currently active. */
	reducedMotion?: boolean;
	/** Callback invoked when the user toggles reduced motion. */
	onToggleReducedMotion?: () => void;
}

/**
 * Floating panel that displays accessibility checker results and
 * provides a toggle for reduced motion mode.
 *
 * The findings are the shared checker's, grouped by severity; choosing one
 * goes to its slide.
 * When there are no issues, a success message is shown instead.
 *
 * @param props - {@link AccessibilityPanelProps}
 * @returns The rendered panel, or `null` when `isOpen` is `false`.
 */
export function AccessibilityPanel({
	isOpen,
	slides,
	onClose,
	onSelectSlide,
	reducedMotion,
	onToggleReducedMotion,
}: AccessibilityPanelProps): React.ReactElement | null {
	const { t } = useTranslation();
	const issues = useMemo(
		() => (isOpen ? collectAccessibilityIssues(slides) : []),
		[isOpen, slides],
	);

	if (!isOpen) {
		return null;
	}

	return (
		<div
			role='dialog'
			aria-label={t('pptx.accessibility.title')}
			className='absolute top-14 right-3 z-40 w-[min(28rem,calc(100%-1.5rem))] rounded border border-border bg-popover shadow-2xl'
		>
			{/* Panel header with issue count and close button */}
			<div className='flex items-center justify-between border-b border-border px-3 py-2'>
				<span className='text-xs uppercase tracking-wide text-foreground'>
					{t('pptx.accessibility.title')}
				</span>
				<div className='flex items-center gap-2'>
					<span className='text-[10px] text-muted-foreground'>
						{t('pptx.accessibility.issueCount', { count: issues.length })}
					</span>
					<button
						type='button'
						onClick={onClose}
						aria-label={t('pptx.accessibility.closePanel')}
						className='rounded px-2 py-1 text-[11px] text-foreground hover:bg-muted hover:text-foreground'
					>
						{t('pptx.accessibility.close')}
					</button>
				</div>
			</div>

			{/* Reduced motion toggle */}
			{onToggleReducedMotion !== undefined && (
				<div className='flex items-center justify-between border-b border-border px-3 py-2'>
					<label htmlFor='reduced-motion-toggle' className='text-xs text-foreground'>
						{t('pptx.accessibility.reduceMotion')}
					</label>
					<button
						id='reduced-motion-toggle'
						type='button'
						role='switch'
						aria-label={t('pptx.accessibility.reduceMotion')}
						aria-checked={reducedMotion ?? false}
						onClick={onToggleReducedMotion}
						className={cn(
							'relative inline-flex h-5 w-9 items-center rounded-full transition-colors',
							reducedMotion ? 'bg-primary' : 'bg-muted-foreground/30',
						)}
					>
						<span
							className={cn(
								'inline-block h-3.5 w-3.5 rounded-full bg-white transition-transform',
								reducedMotion ? 'translate-x-4' : 'translate-x-0.5',
							)}
						/>
					</button>
				</div>
			)}

			{/* Scrollable issue list */}
			<div
				role='region'
				aria-label={t('pptx.accessibility.issuesList')}
				className='max-h-72 overflow-y-auto p-2 space-y-1'
			>
				{issues.length === 0 ? (
					<div className='text-center text-xs text-muted-foreground py-4'>
						{t('pptx.accessibility.noIssues')}
					</div>
				) : (
					groupIssuesBySeverity(issues, t).map((group) => (
						<div key={group.severity} role='list' aria-label={group.label} className='space-y-1'>
							<div
								aria-hidden='true'
								className='px-2 pt-1 text-[11px] font-semibold text-muted-foreground'
							>
								{group.label} ({group.issues.length})
							</div>
							{group.issues.map((issue, index) => (
								<div key={issueTrackKey(issue, index)} role='listitem'>
									<button
										type='button'
										onClick={() => onSelectSlide(issue.slideIndex)}
										className='flex w-full flex-col gap-0.5 rounded px-2 py-1.5 text-left text-xs text-foreground hover:bg-muted'
									>
										<strong className='font-semibold'>{issueTypeLabel(issue.type, t)}</strong>
										<span>{issue.message}</span>
										<span className='text-muted-foreground'>
											{t('pptx.notes.slideN', { n: issue.slideIndex + 1 })}
										</span>
									</button>
								</div>
							))}
						</div>
					))
				)}
			</div>
		</div>
	);
}
