import {
	deleteAutosaveSnapshot,
	formatVersionTimestamp as formatTimestamp,
	formatRelativeTime,
	formatRecoverySize as formatFileSize,
	getRecoveryVersions,
	restoreAutosaveVersion,
	type AutosaveRecord as RecoveryVersion,
	type DocumentStorage,
} from 'ooxml-ui/pptx';
import React, { useEffect, useState } from 'react';
import { LuClock, LuDownload, LuTrash2, LuX } from 'react-icons/lu';

import { useTranslation } from '../i18n/use-translation';

export interface VersionHistoryPanelProps {
	isOpen: boolean;
	filePath: string | undefined;
	storage?: DocumentStorage | undefined;
	onClose: () => void;
	onRestore: (versionData: Uint8Array) => void;
}

// ---------------------------------------------------------------------------
// Component
// ---------------------------------------------------------------------------

export function VersionHistoryPanel({
	isOpen,
	filePath,
	storage,
	onClose,
	onRestore,
}: VersionHistoryPanelProps): React.ReactElement | null {
	const { t } = useTranslation();
	const [shown, setShown] = useState<{
		storage: DocumentStorage | undefined;
		path: string;
		versions: RecoveryVersion[];
	}>();
	const [refresh, setRefresh] = useState(0);
	const [restoringKey, setRestoringKey] = useState<string | null>(null);
	const [deletingKey, setDeletingKey] = useState<string | null>(null);
	const current = shown && shown.path === filePath && shown.storage === storage;
	const versions = current ? shown.versions : [];
	const loading = !!filePath && !current;

	useEffect(() => {
		setShown(undefined);
		if (!isOpen || !filePath) return;
		let active = true;
		void getRecoveryVersions(filePath, storage).then((entries) => {
			if (active) setShown({ path: filePath, storage, versions: entries });
		});
		return () => {
			active = false;
		};
	}, [isOpen, filePath, storage, refresh]);

	const handleRestore = async (version: RecoveryVersion) => {
		if (deletingKey || !versions.includes(version)) return;
		setRestoringKey(version.key);
		try {
			await restoreAutosaveVersion(version, storage, onRestore);
			onClose();
		} finally {
			setRestoringKey(null);
		}
	};

	const handleDelete = async (version: RecoveryVersion) => {
		if (restoringKey || !versions.includes(version)) return;
		setDeletingKey(version.key);
		try {
			await deleteAutosaveSnapshot(version.key, storage, version);
			setRefresh((value) => value + 1);
		} catch {
			// Keep the displayed version available for retry.
		} finally {
			setDeletingKey(null);
		}
	};

	if (!isOpen) {
		return null;
	}

	return (
		<div className='absolute inset-y-0 right-0 w-80 bg-background border-l border-border z-50 flex flex-col shadow-xl'>
			{/* Header */}
			<div className='flex items-center justify-between px-3 py-2 border-b border-border'>
				<div className='flex items-center gap-2 text-sm font-medium text-foreground'>
					<LuClock className='w-4 h-4' />
					{t('pptx.versionHistory.title')}
				</div>
				<button
					onClick={onClose}
					className='p-1 rounded hover:bg-accent text-muted-foreground hover:text-foreground'
				>
					<LuX className='w-4 h-4' />
				</button>
			</div>

			{/* Content */}
			<div className='flex-1 overflow-y-auto'>
				{loading && (
					<div className='px-3 py-8 text-center text-xs text-muted-foreground'>
						{t('pptx.common.loading')}
					</div>
				)}

				{!loading && versions.length === 0 && (
					<div className='px-3 py-8 text-center text-xs text-muted-foreground'>
						{t('pptx.versionHistory.noVersions')}
					</div>
				)}

				{!loading &&
					versions.map((version) => (
						<div
							key={version.key}
							className='px-3 py-2.5 border-b border-border hover:bg-muted/50 group'
						>
							<div className='flex items-center justify-between'>
								<div className='text-xs text-foreground'>{formatTimestamp(version.timestamp)}</div>
								<div className='text-[10px] text-muted-foreground'>
									{formatRelativeTime(version.timestamp)}
								</div>
							</div>
							<div className='text-[10px] text-muted-foreground mt-0.5'>
								{formatFileSize(version.size)}
							</div>
							<div className='flex items-center gap-1 mt-1.5 opacity-0 group-hover:opacity-100 focus-within:opacity-100 pointer-coarse:opacity-100 transition-opacity'>
								<button
									onClick={() => void handleRestore(version)}
									disabled={restoringKey === version.key}
									className='inline-flex items-center gap-1 px-2 py-1 rounded text-[10px] bg-primary/20 text-primary hover:bg-primary/30 disabled:opacity-40'
								>
									<LuDownload className='w-3 h-3' />
									{restoringKey === version.key
										? t('pptx.common.loading')
										: t('pptx.versionHistory.restore')}
								</button>
								<button
									onClick={() => void handleDelete(version)}
									disabled={deletingKey === version.key}
									className='inline-flex items-center gap-1 px-2 py-1 rounded text-[10px] bg-red-600/20 text-red-400 hover:bg-red-600/30 disabled:opacity-40'
								>
									<LuTrash2 className='w-3 h-3' />
									{t('pptx.common.delete')}
								</button>
							</div>
						</div>
					))}
			</div>
		</div>
	);
}
