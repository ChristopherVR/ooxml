import { loadSlideThumbnail, SlideThumbnail } from 'pptx-react-viewer';
import type { LoadedSlideThumbnail } from 'pptx-react-viewer';
import React, { useEffect, useState } from 'react';

import {
	HOST_FILE_THUMBNAIL_LABEL,
	HOST_FILE_THUMBNAIL_STYLE,
	hostFileThumbnailOptions,
} from '../shared/host-file-thumbnail';

/** A host's file card: slide `slideIndex` of `content`, drawn without opening the deck. */
export function HostFileThumbnail({
	content,
	slideIndex,
}: {
	content: Uint8Array;
	slideIndex: number;
}) {
	const [thumbnail, setThumbnail] = useState<LoadedSlideThumbnail | null>(null);
	useEffect(() => {
		let current = true;
		const loading = loadSlideThumbnail(content, hostFileThumbnailOptions(slideIndex));
		loading.then((loaded) => current && setThumbnail(loaded)).catch(() => {});
		return () => {
			current = false;
			setThumbnail(null);
			loading.then((loaded) => loaded.dispose()).catch(() => {});
		};
	}, [content, slideIndex]);
	return (
		<figure
			aria-label={HOST_FILE_THUMBNAIL_LABEL}
			data-slide-count={thumbnail?.slideCount}
			style={HOST_FILE_THUMBNAIL_STYLE as React.CSSProperties}
		>
			{thumbnail && (
				<SlideThumbnail
					slide={thumbnail.slide}
					templateElements={thumbnail.templateElements}
					canvasSize={thumbnail.canvasSize}
					fieldContext={thumbnail.fieldContext}
					tableStyleContext={thumbnail.tableStyleContext}
				/>
			)}
		</figure>
	);
}
