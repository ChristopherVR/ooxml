/** Live changes of the open file, through the real `PowerPointViewerComponent`. */
import { ViewChild } from '@angular/core';
import { TestBed } from '@angular/core/testing';
import type { ComponentFixture } from '@angular/core/testing';
import { BrowserTestingModule, platformBrowserTesting } from '@angular/platform-browser/testing';
import { provideTranslateService } from '@ngx-translate/core';
import { PptxHandler } from 'pptx-viewer-core';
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
	async settle() {
		fixture?.detectChanges();
		await fixture?.whenStable();
		await new Promise((resolve) => {
			setTimeout(resolve, 20);
		});
		fixture?.detectChanges();
	},
	async mount({ content, onLiveStatus, canEdit, fileName, autosave, storage }) {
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
			hostStorage: storage,
			content,
		};
		for (const [name, value] of Object.entries(inputs)) created.componentRef.setInput(name, value);
		return {
			api: () => created.componentInstance,
			root,
			unmount() {
				created.destroy();
				root.remove();
			},
		};
	},
});
