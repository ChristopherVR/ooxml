import { buildOleEditDialogDescriptor, createOleContentController } from 'ooxml-ui/pptx';
import type { OlePptxElement, PptxElement } from 'pptx-viewer-core';
import React, { useCallback, useEffect, useRef, useState } from 'react';
import { LuX } from 'react-icons/lu';

import { useController } from '../hooks/useController';
import { useModalFocus } from '../hooks/useModalFocus';
import { useTranslation } from '../i18n/use-translation';
import { DialogFooter } from './DialogFooter';
import { OleDeckEditor, OleDocumentEditor, OleSheetGridEditor } from './OleEditorDialogTabs';

/** Props for {@link OleEditorDialog}. */
export interface OleEditorDialogProps {
	isOpen: boolean;
	onClose: () => void;
	element: OlePptxElement;
	onUpdateElement: (updates: Partial<PptxElement>) => void;
}

/**
 * "Edit content" dialog for an embedded OLE object: a spreadsheet grid,
 * document paragraph list, or nested-deck slide title list depending on
 * the payload kind (`buildOleEditDialogDescriptor`), plus a Replace File
 * action always available regardless of kind.
 *
 * The shared `createOleContentController` loads the codecs when the dialog
 * opens and writes each edit back, through the same `onUpdateElement` patch
 * API every other inspector field already uses, so undo/history/collaboration
 * sync works exactly like a typed-field edit.
 */
export function OleEditorDialog({
	isOpen,
	onClose,
	element,
	onUpdateElement,
}: OleEditorDialogProps): React.ReactElement | null {
	const { t } = useTranslation();
	const dialogRef = useRef<HTMLDivElement>(null);
	const fileInputRef = useRef<HTMLInputElement>(null);
	const descriptor = buildOleEditDialogDescriptor(element);

	const [controller] = useState(() => createOleContentController());
	const { loading, content, errorKey } = useController(controller);

	useEffect(() => {
		if (isOpen) {
			controller.open(element, (patch) => onUpdateElement(patch as Partial<PptxElement>));
		} else {
			controller.close();
		}
	}, [controller, isOpen, element, onUpdateElement]);
	useEffect(() => () => controller.close(), [controller]);

	const handleReplaceFile = useCallback(
		async (file: File) => {
			if (await controller.replaceFile(file)) {
				onClose();
			}
		},
		[controller, onClose],
	);

	// Focus goes in and stays in, Escape closes, and focus returns to the opener.
	useModalFocus(isOpen, dialogRef, onClose);

	if (!isOpen) {
		return null;
	}

	return (
		<div
			className='fixed inset-0 z-[9999] flex items-center justify-center bg-black/60 backdrop-blur-sm'
			onClick={(e) => {
				if (e.target === e.currentTarget) {
					onClose();
				}
			}}
		>
			{/* eslint-disable-next-line jsx-a11y/no-noninteractive-element-interactions -- stopPropagation only */}
			<div
				ref={dialogRef}
				className='bg-background border border-border rounded-xl shadow-2xl w-[560px] max-h-[80vh] flex flex-col overflow-hidden'
				onClick={(e) => e.stopPropagation()}
				role='dialog'
				aria-modal='true'
				tabIndex={-1}
				aria-label={t(descriptor.titleKey)}
			>
				<div className='flex items-center justify-between px-5 py-3 border-b border-border'>
					<h2 className='text-sm font-semibold text-foreground'>{t(descriptor.titleKey)}</h2>
					<button
						type='button'
						onClick={onClose}
						className='p-1 rounded hover:bg-accent text-muted-foreground hover:text-foreground transition-colors'
						aria-label={t('pptx.settings.close')}
					>
						<LuX className='w-4 h-4' />
					</button>
				</div>

				<div className='flex-1 overflow-y-auto px-5 py-4 space-y-3 text-sm'>
					{descriptor.contentTab && loading && (
						<p className='text-muted-foreground text-xs'>{t('pptx.ole.editDialog.loading')}</p>
					)}
					{errorKey && (
						<p role='alert' className='text-destructive text-xs'>
							{t(errorKey)}
						</p>
					)}

					{content?.kind === 'sheet' && (
						<OleSheetGridEditor
							key={content.revision}
							grid={content.grid}
							onCellEdit={controller.editCell}
							t={t}
						/>
					)}
					{content?.kind === 'document' && (
						<OleDocumentEditor
							key={content.revision}
							paragraphs={content.paragraphs}
							onEdit={controller.editParagraph}
							t={t}
						/>
					)}
					{content?.kind === 'deck' && (
						<OleDeckEditor
							key={content.revision}
							slides={content.slides}
							onEdit={controller.editSlideText}
							t={t}
						/>
					)}
					{!descriptor.contentTab && (
						<p className='text-muted-foreground text-xs'>{t('pptx.ole.editDialog.unsupported')}</p>
					)}
				</div>

				<div className='flex items-center justify-between gap-2 px-5 py-3 border-t border-border'>
					<input
						ref={fileInputRef}
						type='file'
						className='hidden'
						onChange={(e) => {
							const file = e.target.files?.[0];
							// The same file can be chosen again after a failure.
							e.target.value = '';
							if (file) {
								void handleReplaceFile(file);
							}
						}}
					/>
					<DialogFooter
						actions={[
							{ id: 'replace', label: t('pptx.ole.editDialog.replaceFile'), align: 'start' },
							{ id: 'save', label: t('pptx.ole.editDialog.save'), variant: 'primary' },
						]}
						onAction={(id) => (id === 'replace' ? fileInputRef.current?.click() : onClose())}
					/>
				</div>
			</div>
		</div>
	);
}
