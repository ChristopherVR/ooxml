import { Component, ElementRef, signal } from '@angular/core';
import { TestBed } from '@angular/core/testing';
import { BrowserTestingModule, platformBrowserTesting } from '@angular/platform-browser/testing';
import { TranslateService } from '@ngx-translate/core';
import {
	DEFAULT_VIEWER_OPTIONS,
	EMPTY_RESOLVED_CUSTOMIZATION,
	registerPptxWebControls,
	registerSharedSlideRoom,
	writeSlidesToYDoc,
} from 'ooxml-ui/pptx';
import type { PptxComment, PptxSlide } from 'pptx-viewer-core';
import { afterEach, beforeAll, describe, expect, it, vi } from 'vitest';
import * as Y from 'yjs';

import { CommentReadStateService } from './comment-read-state.service';
import { CommentsPanelStateService } from './comments-panel-state.service';
import { EditorStateService } from './editor-state.service';
import { ReviewCommentsNavigationService } from './review-comments-navigation.service';
import { RibbonReviewSectionComponent } from './ribbon-review-section.component';
import { ViewerCustomizationService } from './viewer-customization.service';
import { ViewerOptionsService } from './viewer-options.service';

/** The first read loads code; on a busy machine that takes a while. */
const LOADED = 10_000;

registerPptxWebControls();
beforeAll(() => TestBed.initTestEnvironment(BrowserTestingModule, platformBrowserTesting()));
afterEach(() => TestBed.resetTestingModule());

const comment = (id: string, author: string): PptxComment => ({
	id,
	author,
	text: id,
	createdAt: new Date().toISOString(),
});
const ink = { id: 'i', type: 'ink', x: 0, y: 0, width: 9, height: 9, inkPaths: ['M 0 0 L 9 9'] };

@Component({
	selector: 'pptx-test-viewer',
	standalone: true,
	imports: [RibbonReviewSectionComponent],
	template: '<pptx-ribbon-review-section [canEdit]="editable" />',
})
class TestViewerComponent {
	editable = false;
}

function mount({ enabled = true, editable = false, seen = vi.fn(async () => {}) } = {}) {
	const slides = signal([
		{ id: 's1', elements: [ink], comments: [comment('mine', 'Ada'), comment('bob', 'Bob')] },
	] as unknown as PptxSlide[]);
	const provider = { read: async () => [], markRead: vi.fn(async () => {}) };
	const customization = {
		...EMPTY_RESOLVED_CUSTOMIZATION,
		commentReadState: { enabled, provider },
		slideChanges: { enabled: true, provider: { read: async () => [], markRead: seen } },
	};
	const editor = {
		slides,
		applyReplacement: (next: PptxSlide[]) => slides.set(next),
		updateSlide: (index: number, patch: Partial<PptxSlide>) =>
			slides.update((all) => all.map((s, i) => (i === index ? { ...s, ...patch } : s))),
	};
	TestBed.configureTestingModule({
		imports: [TestViewerComponent],
		providers: [
			{ provide: TranslateService, useValue: { instant: (key: string) => key } },
			{ provide: ElementRef, useValue: new ElementRef(document.createElement('div')) },
			{ provide: EditorStateService, useValue: editor },
			{ provide: ViewerOptionsService, useValue: { options: signal(DEFAULT_VIEWER_OPTIONS) } },
			{ provide: ViewerCustomizationService, useValue: { resolved: signal(customization) } },
			ReviewCommentsNavigationService,
			CommentReadStateService,
			CommentsPanelStateService,
		],
	});
	const read = TestBed.inject(CommentReadStateService);
	read.attach({ activeSlideIndex: () => 0, viewing: () => false, author: () => 'Ada' });
	const fixture = TestBed.createComponent(TestViewerComponent);
	fixture.componentInstance.editable = editable;
	fixture.detectChanges();
	const element = fixture.nativeElement as HTMLElement;
	const markAll = () =>
		element.querySelector('[data-ribbon-control="review.compare.markAllRead"]')!;
	return { fixture, element, slides, provider, read, markAll };
}

describe('what the user has not read', () => {
	it('tells the ribbon, and Mark All as Read clears it in a read-only deck too', async () => {
		const { fixture, slides, provider, read, markAll } = mount();
		await vi.waitFor(() => {
			fixture.detectChanges();
			expect(markAll().getAttribute('badge')).toBe('1');
		}, LOADED);
		const [mine, bob] = slides()[0]!.comments!;
		expect([read.state().isNew(mine!), read.state().isNew(bob!)]).toStrictEqual([false, true]);
		expect(read.state().unreadBySlide).toStrictEqual([1]);
		markAll().shadowRoot!.querySelector('button')!.click();
		fixture.detectChanges();
		expect(markAll().hasAttribute('disabled')).toBeTruthy();
		await vi.waitFor(() => expect(provider.markRead).toHaveBeenCalledOnce(), LOADED);
	});

	it('knows a comment written here, under any name', async () => {
		const { fixture, read } = mount({ editable: true });
		const panel = TestBed.inject(CommentsPanelStateService);
		panel.attach({
			activeSlideIndex: () => 0,
			canEdit: () => true,
			authorName: () => 'You',
			selectedElementId: () => undefined,
		});
		panel.controller.setDraft('s1', 'Mine');
		panel.controller.add(0);
		await vi.waitFor(() => {
			fixture.detectChanges();
			expect(read.state().ribbon?.unread).toBe(1);
		}, LOADED);
	});

	it('shows nothing when the host has it off', () => {
		const { markAll, read } = mount({ enabled: false });
		expect(read.state().ribbon).toBeUndefined();
		expect(markAll().getAttribute('title')).toBe('Unread comments are not marked here');
	});

	it('deletes the ink of the deck from the menu of Hide Ink', () => {
		const { element, slides } = mount({ editable: true });
		element.querySelector('pptx-ui-ribbon-section')!.runMenuRow('review.ink.deleteAll');
		expect(slides()[0]!.elements).toStrictEqual([]);
	});
});

describe('slides that others changed', () => {
	it('tells the thumbnails and the ribbon until Mark All as Read', async () => {
		const seen = vi.fn(async () => {});
		const { fixture, slides, read, markAll } = mount({ seen });
		const cleanups: (() => void)[] = [];
		const doc = new Y.Doc();
		writeSlidesToYDoc(slides(), doc as never, {
			createMap: () => new Y.Map() as never,
			createArray: () => new Y.Array() as never,
			createText: () => new Y.Text() as never,
		});
		cleanups.push(registerSharedSlideRoom(doc, { roomId: 'room', userName: 'Ada' }));
		await vi.waitFor(() => expect(seen).toHaveBeenCalled(), LOADED);
		// Somebody else changes the first slide.
		const other = new Y.Doc();
		Y.applyUpdate(other, Y.encodeStateAsUpdate(doc));
		(other.getArray('pptx:slides').get(0) as Y.Map<unknown>).set('backgroundColor', '#000000');
		Y.applyUpdate(doc, Y.encodeStateAsUpdate(other), 'remote');
		await vi.waitFor(() => {
			fixture.detectChanges();
			expect(read.state().slideChanges?.changed).toStrictEqual([true]);
		}, LOADED);
		fixture.detectChanges();
		expect(markAll().getAttribute('badge')).toBe('2');
		markAll().shadowRoot!.querySelector('button')!.click();
		fixture.detectChanges();
		expect(read.state().slideChanges?.changed).toStrictEqual([false]);
		cleanups.forEach((cleanup) => cleanup());
	});
});
