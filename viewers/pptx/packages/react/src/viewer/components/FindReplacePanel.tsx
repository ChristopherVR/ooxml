import { findReplaceBarView } from 'ooxml-ui/pptx';
import type { FindReplaceProgress } from 'ooxml-ui/pptx';
import React, { useRef, useEffect, useCallback } from 'react';
import {
	LuSearch,
	LuReplace,
	LuChevronUp,
	LuChevronDown,
	LuX,
	LuCaseSensitive,
} from 'react-icons/lu';

import { useIsomorphicLayoutEffect } from '../hooks/useIsomorphicLayoutEffect';
import { useTranslation } from '../i18n/use-translation';
import { WebCheckbox } from './WebControls';

export interface FindReplacePanelProps {
	findQuery: string;
	replaceQuery: string;
	findMatchCase: boolean;
	findIncludeNotes?: boolean;
	findIncludeChartTitles?: boolean;
	findIncludeChartData?: boolean;
	onSetFindIncludeChartTitles?: (value: boolean) => void;
	onSetFindIncludeChartData?: (value: boolean) => void;
	onSetFindIncludeNotes?: (value: boolean) => void;
	findResults: ReadonlyArray<{
		slideIndex: number;
		elementId: string;
		segmentIndex: number;
		startOffset: number;
		length: number;
		readOnly?: boolean;
	}>;
	findResultIndex: number;
	/** While slides are still loading: what the search leaves out, and a Replace All that waits. */
	findProgress?: FindReplaceProgress;
	onSetFindQuery: (query: string) => void;
	onSetReplaceQuery: (query: string) => void;
	onSetFindMatchCase: (matchCase: boolean) => void;
	onPerformFind: () => void;
	onNavigateResult: (direction: 1 | -1) => void;
	onReplace: () => void;
	/** The Replace All button; while one waits (`findProgress`) the button takes it back. */
	onReplaceAll: () => void;
	onClose: () => void;
}

const ic = 'w-3.5 h-3.5';
const btnBase =
	'inline-flex items-center justify-center rounded p-1 transition-colors disabled:opacity-40 disabled:cursor-not-allowed';
const btnGhost = `${btnBase} hover:bg-accent text-muted-foreground hover:text-foreground`;
const btnAction = `${btnBase} px-2 py-1 bg-muted hover:bg-accent text-foreground text-xs`;

export function FindReplacePanel({
	findQuery,
	replaceQuery,
	findMatchCase,
	findIncludeNotes = false,
	findIncludeChartTitles = true,
	findIncludeChartData = false,
	onSetFindIncludeChartTitles,
	onSetFindIncludeChartData,
	onSetFindIncludeNotes,
	findResults,
	findResultIndex,
	findProgress,
	onSetFindQuery,
	onSetReplaceQuery,
	onSetFindMatchCase,
	onPerformFind,
	onNavigateResult,
	onReplace,
	onReplaceAll,
	onClose,
}: FindReplacePanelProps): React.ReactElement {
	const { t } = useTranslation();
	const searchInputRef = useRef<HTMLInputElement>(null);

	/* Focus the search field before paint so the newly opened bar can be used immediately. */
	useIsomorphicLayoutEffect(() => {
		searchInputRef.current?.focus();
	}, []);

	/* Search the kept query when the bar opens; a new query or scope searches as it is set */
	useEffect(() => {
		onPerformFind();
		// eslint-disable-next-line react-hooks/exhaustive-deps
	}, []);

	const handlePanelKeyDown = useCallback(
		(event: React.KeyboardEvent<HTMLDivElement>) => {
			if (event.key === 'Escape' && !event.defaultPrevented) {
				event.preventDefault();
				event.stopPropagation();
				onClose();
			}
		},
		[onClose],
	);

	const handleSearchKeyDown = useCallback(
		(event: React.KeyboardEvent<HTMLInputElement>) => {
			if (event.key === 'Enter') {
				if (event.shiftKey) {
					onNavigateResult(-1);
				} else {
					onNavigateResult(1);
				}
			}
		},
		[onNavigateResult],
	);

	const handleReplaceKeyDown = useCallback(
		(event: React.KeyboardEvent<HTMLInputElement>) => {
			if (event.key === 'Enter') {
				onReplace();
			}
		},
		[onReplace],
	);

	const hasResults = findResults.length > 0;
	const view = findReplaceBarView(findResults, findResultIndex, findProgress);
	const matchCountLabel = hasResults
		? t('pptx.findReplace.matchCount', { current: findResultIndex + 1, total: findResults.length })
		: findQuery.length > 0
			? t('pptx.findReplace.noMatches')
			: '';

	return (
		<div
			className='absolute top-2 right-2 z-40 bg-popover border border-border rounded-lg shadow-lg p-3 text-xs text-foreground w-80 backdrop-blur'
			onKeyDown={handlePanelKeyDown}
		>
			{/* Header */}
			<label>
				<WebCheckbox
					aria-label={t('pptx.findReplace.includeChartTitles')}
					checked={findIncludeChartTitles}
					onChange={(event) => onSetFindIncludeChartTitles?.(event.target.checked)}
				/>
				{t('pptx.findReplace.includeChartTitles')}
			</label>
			<label>
				<WebCheckbox
					aria-label={t('pptx.findReplace.includeChartData')}
					checked={findIncludeChartData}
					onChange={(event) => onSetFindIncludeChartData?.(event.target.checked)}
				/>
				{t('pptx.findReplace.includeChartData')}
			</label>
			<div className='flex items-center justify-between mb-2'>
				<label>
					<WebCheckbox
						aria-label={t('pptx.findReplace.includeNotes')}
						checked={findIncludeNotes}
						onChange={(event) => onSetFindIncludeNotes?.(event.target.checked)}
					/>
					{t('pptx.findReplace.includeNotes')}
				</label>
				<span className='font-semibold text-sm inline-flex items-center gap-1.5'>
					<LuSearch className={ic} />
					{t('pptx.findReplace.title')}
				</span>
				<button
					type='button'
					className={btnGhost}
					onClick={onClose}
					title={t('pptx.findReplace.closeEscape')}
					aria-label={t('pptx.findReplace.closeAriaLabel')}
				>
					<LuX className={ic} />
				</button>
			</div>

			{/* Search row */}
			<div className='flex items-center gap-1 mb-1.5'>
				<div className='relative flex-1'>
					<input
						ref={searchInputRef}
						type='text'
						value={findQuery}
						onChange={(e) => onSetFindQuery(e.target.value)}
						onKeyDown={handleSearchKeyDown}
						placeholder={t('pptx.findReplace.findPlaceholder')}
						className='w-full bg-muted border border-border rounded px-2 py-1 pr-7 text-xs text-foreground placeholder-muted-foreground focus:border-primary focus:outline-none'
						aria-label={t('pptx.findReplace.searchText')}
					/>
					<button
						type='button'
						className={`absolute right-1 top-1/2 -translate-y-1/2 p-0.5 rounded transition-colors ${
							findMatchCase
								? 'bg-primary/80 text-white'
								: 'text-muted-foreground hover:text-foreground hover:bg-accent'
						}`}
						onClick={() => onSetFindMatchCase(!findMatchCase)}
						title={t('pptx.findReplace.matchCase')}
						aria-label={t('pptx.findReplace.toggleMatchCase')}
						aria-pressed={findMatchCase}
					>
						<LuCaseSensitive className={ic} />
					</button>
				</div>
				<button
					type='button'
					className={btnGhost}
					onClick={() => onNavigateResult(-1)}
					disabled={!hasResults}
					title={t('pptx.findReplace.previousMatch')}
					aria-label={t('pptx.findReplace.previousMatch')}
				>
					<LuChevronUp className={ic} />
				</button>
				<button
					type='button'
					className={btnGhost}
					onClick={() => onNavigateResult(1)}
					disabled={!hasResults}
					title={t('pptx.findReplace.nextMatch')}
					aria-label={t('pptx.findReplace.nextMatch')}
				>
					<LuChevronDown className={ic} />
				</button>
			</div>

			{/* Match count */}
			{matchCountLabel && (
				<div className='text-[11px] text-muted-foreground mb-2 pl-0.5 tabular-nums'>
					{matchCountLabel}
				</div>
			)}

			{/* Replace row */}
			<div className='flex items-center gap-1 mb-2'>
				<div className='relative flex-1'>
					<LuReplace className='absolute left-2 top-1/2 -translate-y-1/2 w-3 h-3 text-muted-foreground' />
					<input
						type='text'
						value={replaceQuery}
						onChange={(e) => onSetReplaceQuery(e.target.value)}
						onKeyDown={handleReplaceKeyDown}
						placeholder={t('pptx.findReplace.replacePlaceholder')}
						className='w-full bg-muted border border-border rounded pl-7 pr-2 py-1 text-xs text-foreground placeholder-muted-foreground focus:border-primary focus:outline-none'
						aria-label={t('pptx.findReplace.replacementText')}
					/>
				</div>
			</div>

			{/* Action buttons */}
			{view.noteKey && (
				<p role='status' className='mb-2 text-[11px] text-muted-foreground'>
					{t(view.noteKey)}
				</p>
			)}
			{view.hasReadOnly && (
				<p role='status'>
					{t(
						findIncludeChartData
							? 'pptx.findReplace.readOnlyChartText'
							: 'pptx.findReplace.readOnlyChartTitle',
					)}
				</p>
			)}
			<div className='flex items-center gap-1.5'>
				<button
					type='button'
					className={btnAction}
					onClick={onReplace}
					disabled={!view.replaceCurrent}
					title={t('pptx.findReplace.replaceCurrent')}
				>
					{t('pptx.findReplace.replace')}
				</button>
				<button
					type='button'
					className={btnAction}
					onClick={onReplaceAll}
					disabled={!view.replaceAll}
					title={t(view.replaceAllLabelKey)}
				>
					{t(view.replaceAllKey)}
				</button>
			</div>
		</div>
	);
}
