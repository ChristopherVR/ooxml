import type { CloudFileProvider, CloudOpenedFile } from 'ooxml-ui/pptx';
import { createContext, useContext } from 'react';

/**
 * The cloud places of File > Open (the `fileProviders` prop), and how the chrome tells the viewer
 * that a file was opened from one.
 * `PowerPointViewer` provides it; standalone consumers see no providers.
 */
export interface ViewerCloudFiles {
	providers: readonly CloudFileProvider[];
	open: (file: CloudOpenedFile) => void;
}

const NONE: ViewerCloudFiles = { providers: [], open: () => undefined };

export const ViewerCloudFilesContext = createContext<ViewerCloudFiles>(NONE);

export function useViewerCloudFiles(): ViewerCloudFiles {
	return useContext(ViewerCloudFilesContext);
}
