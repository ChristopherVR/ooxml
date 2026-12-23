/**
 * A keyless peer-to-peer link says why it cannot join, on the page.
 *
 * The viewer mounts on a webrtc session config without its secret (what opening
 * `?room=...&transport=webrtc` with no `#key=` gives a demo), and the status bar shows
 * the same pill the other bindings show: "Connection error", a Retry button, and the
 * reason as the pill's tooltip, without opening Share.
 */
import { TestBed } from '@angular/core/testing';
import type { ComponentFixture } from '@angular/core/testing';
import { BrowserTestingModule, platformBrowserTesting } from '@angular/platform-browser/testing';
import { provideTranslateService, TranslateService } from '@ngx-translate/core';
import { preparePackageSlides } from 'ooxml-core/pptx/editor/render/collaboration-sync';
import { readSlidesFromYDoc, writeSlidesToYDoc } from 'ooxml-ui/pptx';
import { PptxHandler } from 'pptx-viewer-core';
import { afterEach, beforeAll, describe, expect, it } from 'vitest';
import { Awareness } from 'y-protocols/awareness';
import * as Y from 'yjs';

import {
	editableDeck,
	factories,
} from '../../../../../../src/core/pptx/__tests__/helpers/package-collaboration';
import { translationsEn } from '../../../../../../src/ui/src/pptx/i18n';
import { resolveViewerComponentResources } from './component-resources.test-support';
import { PowerPointViewerComponent } from './power-point-viewer.component';
import { declareSignalFields } from './signal-inputs.test-support';

beforeAll(async () => {
	declareSignalFields(PowerPointViewerComponent, import.meta.dirname);
	TestBed.initTestEnvironment(BrowserTestingModule, platformBrowserTesting());
	await resolveViewerComponentResources();
});

afterEach(() => TestBed.resetTestingModule());

async function settle(fixture: ComponentFixture<unknown>, done: () => boolean): Promise<void> {
	for (let attempt = 0; attempt < 100 && !done(); attempt += 1) {
		fixture.detectChanges();
		await fixture.whenStable();
		await new Promise((resolve) => {
			setTimeout(resolve, 20);
		});
	}
	fixture.detectChanges();
}

describe('collaboration status (Angular viewer)', () => {
	it('draws original package media from a restored room without writing the display URLs', async () => {
		const content = await editableDeck(2);
		const writer = new Y.Doc();
		const doc = new Y.Doc();
		const awareness = new Awareness(doc);
		const handler = new PptxHandler();
		try {
			const { slides } = await handler.load(content.slice().buffer);
			const seed = preparePackageSlides(slides, content, 0);
			if (typeof seed === 'string') throw new Error(seed);
			writeSlidesToYDoc(seed, writer, factories);
			Y.applyUpdate(doc, Y.encodeStateAsUpdate(writer));
			const shared = readSlidesFromYDoc(doc)[0]!;
			const picture = shared.elements.find((element) => element.type === 'picture');
			expect(picture?.imagePath).toBeDefined();
			expect(shared.backgroundImagePath).toBeDefined();
			TestBed.configureTestingModule({ providers: [provideTranslateService()] });
			const fixture = TestBed.createComponent(PowerPointViewerComponent);
			fixture.componentRef.setInput('content', content);
			fixture.componentRef.setInput('collaboration', {
				roomId: 'original-pictures',
				serverUrl: '',
				userName: 'Reader',
				role: 'viewer',
				packageBackedMedia: true,
				externalSession: {
					doc,
					awareness,
					getSnapshot: () => ({ status: 'connected', synced: true }),
					subscribe: () => () => {},
				},
			});
			const root = fixture.nativeElement as HTMLElement;
			const stagePicture = () =>
				root.querySelector(`[data-pptx-viewport] [data-element-id="${picture?.id}"] img`);
			const isPaintingPackagePicture = () =>
				/^(?:blob:|data:image\/)/u.test(stagePicture()?.getAttribute('src') ?? '');
			await settle(fixture, isPaintingPackagePicture);
			expect(isPaintingPackagePicture()).toBe(true);
			expect(Y.encodeStateAsUpdate(doc)).toEqual(Y.encodeStateAsUpdate(writer));
			fixture.destroy();
		} finally {
			handler.dispose();
			awareness.destroy();
			doc.destroy();
			writer.destroy();
		}
	});

	it('shows a keyless link as a visible error with Retry and the reason', async () => {
		const { handler, data } = await PptxHandler.create({ initialSlideCount: 1 });
		const content = await handler.save(data.slides);
		handler.dispose();
		TestBed.configureTestingModule({ providers: [provideTranslateService()] });
		const translate = TestBed.inject(TranslateService);
		translate.setTranslation('en', translationsEn);
		translate.use('en');
		const fixture = TestBed.createComponent(PowerPointViewerComponent);
		fixture.componentRef.setInput('content', content);
		fixture.componentRef.setInput('collaboration', {
			roomId: 'keyless-room',
			serverUrl: '',
			userName: 'Ada',
			transport: 'webrtc',
		});
		const root = fixture.nativeElement as HTMLElement;
		const pill = () =>
			root.querySelector<HTMLElement>(
				'[slot="collaboration"] [data-testid="collaboration-status"]',
			);
		await settle(fixture, () => pill() !== null);

		const status = pill();
		expect(status).not.toBeNull();
		expect(status!.textContent).toContain(translationsEn['pptx.collaboration.status.error']);
		expect(status!.getAttribute('title')).toBe(
			translationsEn['pptx.collaboration.failure.missingSecret'],
		);
		const retry = status!.querySelector('button');
		expect(retry?.textContent?.trim()).toBe(translationsEn['pptx.collaboration.retry']);
		// One status region, so the reason is not announced twice.
		expect(root.querySelectorAll('[data-testid="collaboration-status"]')).toHaveLength(1);
		fixture.destroy();
	});
});
