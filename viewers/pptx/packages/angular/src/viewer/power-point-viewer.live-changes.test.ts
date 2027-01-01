import { ViewChild } from '@angular/core';
import { TestBed } from '@angular/core/testing';
import type { ComponentFixture } from '@angular/core/testing';
import { BrowserTestingModule, platformBrowserTesting } from '@angular/platform-browser/testing';
import { provideTranslateService } from '@ngx-translate/core';
/** Live changes of the open file, through the real `PowerPointViewerComponent`. */
import JSZip from 'jszip';
import { createModifyVerifier, PptxHandler } from 'pptx-viewer-core';
import { afterEach, beforeAll } from 'vitest';

import { describeLiveChanges } from '../../../shared/test-utils/live-changes-contract.mjs';
import { resolveViewerComponentResources } from './component-resources.test-support';
import { PowerPointViewerComponent } from './power-point-viewer.component';
import { declareSignalFields } from './signal-inputs.test-support';

beforeAll(async () => {
	declareSignalFields(PowerPointViewerComponent, import.meta.dirname);
	// The compiler finds this query in the source; plain JIT has to be told, as for the inputs.
	ViewChild('viewerRoot', { isSignal: true } as { static?: boolean })(
		PowerPointViewerComponent.prototype,
		'viewerRoot',
	);
	TestBed.initTestEnvironment(BrowserTestingModule, platformBrowserTesting());
	await resolveViewerComponentResources();
});

let fixture: ComponentFixture<PowerPointViewerComponent> | undefined;

afterEach(() => {
	fixture = undefined;
	TestBed.resetTestingModule();
});

describeLiveChanges({
	Handler: PptxHandler,
	JSZip,
	createModifyVerifier,
	async settle() {
		fixture?.detectChanges();
		await fixture?.whenStable();
		await new Promise((resolve) => {
			setTimeout(resolve, 20);
		});
		fixture?.detectChanges();
	},
	async mount({ content, onLiveStatus, canEdit, fileName, filePath, autosave, storage }) {
		// One test mounts two viewers, one after the other.
		TestBed.resetTestingModule();
		TestBed.configureTestingModule({ providers: [provideTranslateService()] });
		const created = TestBed.createComponent(PowerPointViewerComponent);
		fixture = created;
		const root = created.nativeElement as HTMLElement;
		document.body.append(root);
		if (onLiveStatus) created.componentInstance.liveStatus.subscribe(onLiveStatus);
		const inputs = {
			googleFonts: false,
			autosaveInput: autosave,
			canEditInput: canEdit,
			hostFileName: fileName,
			hostFilePath: filePath,
			hostStorage: storage,
			content,
		};
		for (const [name, value] of Object.entries(inputs)) created.componentRef.setInput(name, value);
		return {
			api: () => created.componentInstance,
			root,
			update({ content: next, fileName: name, storage: target }) {
				if (target) created.componentRef.setInput('hostStorage', target);
				if (name) created.componentRef.setInput('hostFileName', name);
				if (next) created.componentRef.setInput('content', next);
			},
			unmount() {
				created.destroy();
				root.remove();
			},
		};
	},
});
