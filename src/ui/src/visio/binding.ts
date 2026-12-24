import type { CloudOpenedFile } from 'ooxml-core/embedding';
import type { VisioEdit, CreateVsdxOptions } from 'ooxml-core/visio';
import type { ViewerCallbacks, VsdxSource, VisioShapeSelection } from 'ooxml-core/visio/ui';
import { eventKeys } from 'ooxml-core/visio/ui';
import { propertyKeys, type ViewerOptions } from './viewer-properties';
import { registerVisioViewer, type VisioViewerElement } from './viewer-element';
import type { ViewerController } from './controller';
import type { SvgExportOptions, SvgExportResult } from './export-svg';
import type { CurrentPagePrintSnapshotOptions, PrintSnapshot } from './print-snapshot';
import type { VsdxExportResult, VisioTemplateId } from 'ooxml-core/visio/ui';

export interface MountedViewer {
	readonly element: VisioViewerElement;
	readonly controller: ViewerController;
	update(options: ViewerOptions): void;
	/** `fileName` names bytes or a blob in the title bar (a File carries its own name). */
	load(source: VsdxSource, fileName?: string): Promise<void>;
	createBlankDrawing(options?: CreateVsdxOptions): Promise<void>;
	createFromTemplate(template: VisioTemplateId): Promise<void>;
	/** Opens a file from a `CloudFileProvider`, as File > Open > OneDrive does (storage, read-only). */
	openCloudFile(file: CloudOpenedFile): Promise<void>;
	/** Turns AutoSave on or off for the open drawing, as the switch in the title bar does. */
	setLiveEnabled(isEnabled: boolean): void;
	applyEdits(edits: readonly VisioEdit[]): Promise<void>;
	selectShapes(shapes: readonly VisioShapeSelection[]): void;
	selectAll(): void;
	clearSelection(): void;
	duplicateSelection(): Promise<void>;
	copySelection(): Promise<void>;
	cutSelection(): Promise<void>;
	pasteSelection(): Promise<void>;
	replacePlainText(pageId: string, shapeId: string, text: string): Promise<void>;
	undo(): Promise<void>;
	redo(): Promise<void>;
	cancelEdit(): void;
	exportVsdx(): VsdxExportResult;
	/** Includes pending VBA project edits. */
	saveDrawing(): Promise<VsdxExportResult>;
	fit(): void;
	setLayerVisibility(pageId: string, layerId: string, visible: boolean | null): void;
	resetLayerVisibility(pageId?: string): void;
	exportSvg(options?: SvgExportOptions): SvgExportResult;
	createPrintSnapshot(options?: CurrentPagePrintSnapshotOptions): PrintSnapshot;
	destroy(): void;
}
/** One client-only lifecycle adapter; framework wrappers forward to this implementation. */
export function mountViewer(container: HTMLElement, initial: ViewerOptions = {}): MountedViewer {
	registerVisioViewer();
	const element = document.createElement('visio-viewer');
	let destroyed = false;
	let updateRevision = 0;
	let callbacks: ViewerCallbacks = {};
	const listeners = eventKeys.map((name) => {
		const listener = (event: Event): void => {
			const callback = callbacks[name] as ((detail: unknown) => unknown) | undefined;
			// Returning false from a callback cancels a cancelable event (`file-command`).
			if (callback?.((event as CustomEvent).detail) === false && event.cancelable)
				event.preventDefault();
		};
		element.addEventListener(name, listener);
		return { name, listener };
	});
	function assertAlive(): void {
		if (destroyed) throw new Error('The viewer has been destroyed.');
	}
	function update(options: ViewerOptions): void {
		assertAlive();
		const revision = ++updateRevision;
		if ('events' in options) callbacks = options.events ?? {};
		// Partial updates leave omitted properties alone. Set all initial props before connecting.
		for (const key of propertyKeys) {
			// A callback may synchronously replace this patch with a newer update.
			if (destroyed || revision !== updateRevision) break;
			if (!(key in options)) continue;
			if (key === 'limits') element.limits = options.limits;
			else if (key === 'canEdit' && options.canEdit !== undefined)
				element.canEdit = options.canEdit;
			else if (key === 'readOnly' && options.readOnly !== undefined)
				element.readOnly = options.readOnly;
			else if (key === 'locale' && options.locale !== undefined) element.locale = options.locale;
			else if (key === 'document' && options.document !== undefined) {
				if (element.document !== options.document) element.document = options.document;
			} else if (key === 'pageIndex' && options.pageIndex !== undefined)
				element.pageIndex = options.pageIndex;
			else if (key === 'zoom' && options.zoom !== undefined) element.zoom = options.zoom;
			else if (key === 'showToolbar' && options.showToolbar !== undefined)
				element.showToolbar = options.showToolbar;
			else if (key === 'ribbonAddIns' && options.ribbonAddIns !== undefined)
				element.ribbonAddIns = options.ribbonAddIns;
			else if (key === 'collaboration' && options.collaboration !== undefined)
				element.collaboration = options.collaboration;
			else if (key === 'storage' && options.storage !== undefined)
				element.storage = options.storage;
			else if (key === 'fileProviders' && options.fileProviders !== undefined)
				element.fileProviders = options.fileProviders;
			else if (key === 'customization' && options.customization !== undefined)
				element.customization = options.customization;
			else if (key === 'theme' && options.theme !== undefined) element.theme = options.theme;
			else if (key === 'themeColors' && options.themeColors !== undefined)
				element.themeColors = options.themeColors;
			// The element ignores the same files again, so a re-render registers nothing twice.
			else if (key === 'fonts' && options.fonts !== undefined) element.fonts = options.fonts;
		}
	}
	update(initial);
	container.append(element);
	return {
		element,
		controller: element.controller,
		update,
		async load(source, fileName) {
			assertAlive();
			await element.load(source, fileName);
		},
		async createBlankDrawing(options) {
			assertAlive();
			await element.createBlankDrawing(options);
		},
		async openCloudFile(file) {
			assertAlive();
			await element.openCloudFile(file);
		},
		setLiveEnabled(isEnabled) {
			assertAlive();
			element.setLiveEnabled(isEnabled);
		},
		async createFromTemplate(template) {
			assertAlive();
			await element.createFromTemplate(template);
		},
		async applyEdits(edits) {
			assertAlive();
			await element.applyEdits(edits);
		},
		selectShapes(shapes) {
			assertAlive();
			element.selectShapes(shapes);
		},
		selectAll() {
			assertAlive();
			element.selectAll();
		},
		clearSelection() {
			assertAlive();
			element.clearSelection();
		},
		async replacePlainText(pageId, shapeId, text) {
			assertAlive();
			await element.replacePlainText(pageId, shapeId, text);
		},
		async duplicateSelection() {
			assertAlive();
			await element.duplicateSelection();
		},
		async copySelection() {
			assertAlive();
			await element.copySelection();
		},
		async cutSelection() {
			assertAlive();
			await element.cutSelection();
		},
		async pasteSelection() {
			assertAlive();
			await element.pasteSelection();
		},
		async undo() {
			assertAlive();
			await element.undo();
		},
		async redo() {
			assertAlive();
			await element.redo();
		},
		cancelEdit() {
			assertAlive();
			element.cancelEdit();
		},
		exportVsdx() {
			assertAlive();
			return element.exportVsdx();
		},
		saveDrawing() {
			assertAlive();
			return element.saveDrawing();
		},
		fit() {
			assertAlive();
			element.fit();
		},
		setLayerVisibility(pageId, layerId, visible) {
			assertAlive();
			element.setLayerVisibility(pageId, layerId, visible);
		},
		resetLayerVisibility(pageId) {
			assertAlive();
			element.resetLayerVisibility(pageId);
		},
		exportSvg(options) {
			assertAlive();
			return element.exportSvg(options);
		},
		createPrintSnapshot(options) {
			assertAlive();
			return element.createPrintSnapshot(options);
		},
		destroy() {
			if (destroyed) return;
			destroyed = true;
			callbacks = {};
			for (const { name, listener } of listeners) element.removeEventListener(name, listener);
			element.destroy();
			element.remove();
		},
	};
}
