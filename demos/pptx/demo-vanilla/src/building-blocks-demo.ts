import { createViewerBuildingBlocks } from 'pptx-vanilla-viewer';
import type { ViewerBuildingBlocksOptions } from 'pptx-vanilla-viewer';

import { mountBuildingBlocksPanel } from '../../shared/building-blocks-panel';
import { hostFileThumbnailSlide } from '../../shared/host-file-thumbnail';
import { createHostFileThumbnail } from './host-file-thumbnail';

/**
 * `?blocks=1`: a custom shell composed from the vanilla building blocks (toolbar, slides pane,
 * canvas) with the shared host panel that finishes their workflows. The framework-neutral
 * `e2e/pptx/building-blocks.spec.ts` drives it.
 */
export async function mountBuildingBlocksDemo(root: HTMLElement): Promise<void> {
	const response = await fetch(`${import.meta.env.BASE_URL}sample-deck.pptx`);
	const content = new Uint8Array(await response.arrayBuffer());
	let options: ViewerBuildingBlocksOptions = {
		content,
		canEdit: false,
		fileName: 'sample-deck.pptx',
	};
	const blocks = createViewerBuildingBlocks(options);
	const panel = document.createElement('section');
	const securityBar = document.createElement('div');
	const toolbar = document.createElement('div');
	const body = document.createElement('div');
	body.style.cssText = 'display:flex;height:calc(100vh - 160px)';
	const rail = document.createElement('div');
	// The rail's styles are scoped under a `.pptxv` ancestor.
	rail.className = 'pptxv';
	rail.style.cssText = 'width:200px;overflow:auto';
	const canvas = document.createElement('div');
	canvas.style.cssText = 'flex:1;position:relative';
	body.append(rail, canvas);
	root.replaceChildren(panel, securityBar, toolbar, body);
	const host = mountBuildingBlocksPanel(panel, {
		actions: () => blocks.actions,
		state: () => blocks.getState(),
		setCanEdit: (canEdit) => {
			options = { ...options, canEdit };
			blocks.update(options);
		},
		setCollaboration: (collaboration) => {
			options = {
				...options,
				collaboration: collaboration as ViewerBuildingBlocksOptions['collaboration'],
			};
			blocks.update(options);
		},
	});
	blocks.subscribe(() => host.refresh());
	// PowerPoint's security bar for linked pictures and media; the canvas leaves it to the shell.
	blocks.mountExternalContentBar(securityBar);
	blocks.mountToolbar(toolbar);
	blocks.mountSlidesPane(rail);
	blocks.mountCanvas(canvas);
	const fileThumbnailSlide = hostFileThumbnailSlide();
	if (fileThumbnailSlide !== undefined) {
		rail.after(createHostFileThumbnail(content, fileThumbnailSlide));
	}
}
