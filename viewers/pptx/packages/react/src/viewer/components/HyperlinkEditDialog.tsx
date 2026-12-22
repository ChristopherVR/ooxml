import { openDialogDraft, submitDialogDraft } from 'ooxml-ui/pptx';
import type { HyperlinkEditData } from 'ooxml-ui/pptx';
import React, { useId, useState, useRef } from 'react';
import { LuX } from 'react-icons/lu';

import { useModalDismissDrag } from '../hooks';
import { useModalFocus } from '../hooks/useModalFocus';
import { useTranslation } from '../i18n/use-translation';
import { cn } from '../utils';
import { DialogFooter } from './DialogFooter';
import { hyperlinkDraftOf, withHyperlinkDraft } from './hyperlink-edit-draft';
import type { HyperlinkTargetType, HyperlinkActionVerb } from './hyperlink-edit-types';
import { ACTION_VERB_MAP } from './hyperlink-edit-types';
import { detectTargetType, parseEmailUrl, parseSlideFromUrl } from './hyperlink-edit-utils';
import { HyperlinkTabContent } from './HyperlinkTabContent';
import { useViewerCustomizationContext } from './viewer-customization-context';

/**
 * Props for the {@link HyperlinkEditDialog} component.
 */
interface HyperlinkEditDialogProps {
	open: boolean;
	initialUrl?: string;
	initialTooltip?: string;
	initialAction?: string;
	slideCount: number;
	onConfirm: (data: HyperlinkEditData) => void;
	onCancel: () => void;
}

/**
 * Tabbed modal dialog for creating or editing hyperlinks.
 *
 * Supports five target types via tabs: URL, Email, Slide, File, and
 * Action (navigation verbs like next/previous slide). The initial tab
 * is auto-detected from the provided `initialUrl` / `initialAction`.
 *
 * All field state is managed locally and emitted as a single object
 * through `onConfirm` when the user applies the changes.
 *
 * @param props - {@link HyperlinkEditDialogProps}
 * @returns The dialog element, or `null` when `open` is `false`.
 */
export function HyperlinkEditDialog(props: HyperlinkEditDialogProps): React.ReactElement | null {
	// Mounted per opening, so the fields start from the link the element has now.
	return props.open ? <HyperlinkEditForm {...props} /> : null;
}

function HyperlinkEditForm({
	open,
	initialUrl,
	initialTooltip,
	initialAction,
	slideCount,
	onConfirm,
	onCancel,
}: HyperlinkEditDialogProps): React.ReactElement {
	const { t } = useTranslation();
	const customization = useViewerCustomizationContext();
	const { panelStyle, handlers: dragHandlers } = useModalDismissDrag(onCancel);
	const inputRef = useRef<HTMLInputElement>(null);
	const panelRef = useRef<HTMLDivElement>(null);
	const titleId = useId();
	// Focus goes in, stays in, Escape cancels, and focus returns to the opener.
	useModalFocus(open, panelRef, onCancel, inputRef);

	const [initial] = useState((): HyperlinkEditData => {
		const targetType = detectTargetType(initialUrl, initialAction);
		const email = parseEmailUrl(initialUrl || '');
		const data: HyperlinkEditData = {
			targetType,
			url: targetType === 'url' ? initialUrl || '' : '',
			tooltip: initialTooltip || '',
			emailAddress: email.address,
			emailSubject: email.subject,
			slideNumber: parseSlideFromUrl(initialUrl, initialAction),
			filePath: targetType === 'file' ? initialUrl || '' : '',
			actionVerb: (initialAction && ACTION_VERB_MAP[initialAction.toLowerCase()]) || 'nextSlide',
		};
		return withHyperlinkDraft(
			data,
			openDialogDraft(customization, 'hyperlink', hyperlinkDraftOf(data)),
		);
	});
	const [targetType, setTargetType] = useState<HyperlinkTargetType>(initial.targetType);
	const [url, setUrl] = useState(initial.url);
	const [tooltip, setTooltip] = useState(initial.tooltip);
	const [emailAddress, setEmailAddress] = useState(initial.emailAddress);
	const [emailSubject, setEmailSubject] = useState(initial.emailSubject);
	const [slideNumber, setSlideNumber] = useState(initial.slideNumber);
	const [filePath, setFilePath] = useState(initial.filePath);
	const [actionVerb, setActionVerb] = useState<HyperlinkActionVerb>(initial.actionVerb);
	/** Why a host's `dialogHooks.hyperlink` refused the link. */
	const [refusal, setRefusal] = useState('');

	const handleConfirm = () => {
		const data: HyperlinkEditData = {
			targetType,
			url,
			tooltip,
			emailAddress,
			emailSubject,
			slideNumber,
			filePath,
			actionVerb,
		};
		const submission = submitDialogDraft(customization, 'hyperlink', hyperlinkDraftOf(data), t);
		if (submission.status === 'invalid') {
			setRefusal(submission.message);
		} else if (submission.status === 'handled') {
			onCancel();
		} else {
			onConfirm(withHyperlinkDraft(data, submission.draft));
		}
	};

	const tabCls = (active: boolean) =>
		cn(
			'px-3 py-1.5 text-xs rounded-t border-b-2 transition-colors',
			active
				? 'border-primary text-primary font-medium'
				: 'border-transparent text-muted-foreground hover:text-foreground hover:border-border',
		);

	const inputCls =
		'w-full rounded border border-border bg-background px-2.5 py-1.5 text-xs text-foreground outline-none focus:ring-1 focus:ring-primary';

	return (
		<>
			<div style={{ zIndex: 1200 }} className='fixed inset-0 bg-black/40' onClick={onCancel} />
			<div
				style={{ zIndex: 1201 }}
				className='fixed inset-0 flex items-center justify-center pointer-events-none'
			>
				<div
					ref={panelRef}
					role='dialog'
					aria-modal='true'
					aria-labelledby={titleId}
					style={panelStyle}
					className='pointer-events-auto w-[440px] rounded-lg border border-border bg-popover shadow-2xl max-md:fixed max-md:inset-x-0 max-md:bottom-0 max-md:top-auto max-md:w-full max-md:max-h-[88dvh] max-md:overflow-y-auto max-md:rounded-t-2xl max-md:rounded-b-none max-md:border-x-0 max-md:border-b-0 max-md:pb-[max(env(safe-area-inset-bottom),0px)]'
					onClick={(e) => e.stopPropagation()}
				>
					{/* Header — also a swipe-down-to-dismiss grab region on touch. */}
					<div
						{...dragHandlers}
						className='flex items-center justify-between px-4 py-3 border-b border-border touch-none'
					>
						<h2 id={titleId} className='text-sm font-semibold text-foreground'>
							{t('pptx.hyperlink.editTitle')}
						</h2>
						<button
							type='button'
							className='text-muted-foreground hover:text-foreground'
							aria-label={t('pptx.common.close')}
							onClick={onCancel}
						>
							<LuX className='w-4 h-4' />
						</button>
					</div>

					{/* Tab bar */}
					<div className='flex gap-1 px-4 pt-2 border-b border-border'>
						<button
							type='button'
							className={tabCls(targetType === 'url')}
							onClick={() => setTargetType('url')}
						>
							{t('pptx.hyperlink.tabUrl')}
						</button>
						<button
							type='button'
							className={tabCls(targetType === 'email')}
							onClick={() => setTargetType('email')}
						>
							{t('pptx.hyperlink.tabEmail')}
						</button>
						<button
							type='button'
							className={tabCls(targetType === 'slide')}
							onClick={() => setTargetType('slide')}
						>
							{t('pptx.hyperlink.tabSlide')}
						</button>
						<button
							type='button'
							className={tabCls(targetType === 'file')}
							onClick={() => setTargetType('file')}
						>
							{t('pptx.hyperlink.tabFile')}
						</button>
						<button
							type='button'
							className={tabCls(targetType === 'action')}
							onClick={() => setTargetType('action')}
						>
							{t('pptx.hyperlink.tabAction')}
						</button>
					</div>

					{/* Body */}
					<HyperlinkTabContent
						targetType={targetType}
						url={url}
						setUrl={setUrl}
						tooltip={tooltip}
						setTooltip={setTooltip}
						emailAddress={emailAddress}
						setEmailAddress={setEmailAddress}
						emailSubject={emailSubject}
						setEmailSubject={setEmailSubject}
						slideNumber={slideNumber}
						setSlideNumber={setSlideNumber}
						slideCount={slideCount}
						filePath={filePath}
						setFilePath={setFilePath}
						actionVerb={actionVerb}
						setActionVerb={setActionVerb}
						inputRef={inputRef}
						inputCls={inputCls}
						onEnterConfirm={handleConfirm}
					/>

					{refusal && (
						<p role='alert' className='px-4 pb-2 text-xs text-destructive'>
							{refusal}
						</p>
					)}

					{/* Footer */}
					<div className='flex justify-end gap-2 px-4 py-3 border-t border-border'>
						<DialogFooter
							actions={[
								{ id: 'cancel', label: t('pptx.common.cancel') },
								{ id: 'apply', label: t('pptx.common.apply'), variant: 'primary' },
							]}
							onAction={(id) => (id === 'apply' ? handleConfirm() : onCancel())}
						/>
					</div>
				</div>
			</div>
		</>
	);
}
