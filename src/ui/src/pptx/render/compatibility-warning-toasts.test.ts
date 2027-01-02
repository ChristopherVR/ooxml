import { describe, expect, it, vi } from 'vitest';

import {
	compatibilityWarningToasts,
	createRemoteValueNotifier,
	rememberSaveWarnings,
	roomNotices,
	takeSaveWarningToasts,
} from './compatibility-warning-toasts';

describe('compatibilityWarningToasts', () => {
	it('maps a known code to its message key', () => {
		const toasts = compatibilityWarningToasts([
			{ code: 'SAVE_SIGNATURES_STRIPPED', severity: 'warning' },
		]);
		expect(toasts).toStrictEqual([
			{
				id: 'SAVE_SIGNATURES_STRIPPED',
				code: 'SAVE_SIGNATURES_STRIPPED',
				severity: 'warning',
				messageKey: 'pptx.compatibility.saveSignaturesStripped',
				params: undefined,
			},
		]);
	});

	it('explains the losses in a PowerPoint copy of an OpenDocument presentation', () => {
		const [toast] = compatibilityWarningToasts([
			{ code: 'ODP_TEXT_ONLY_IMPORT', severity: 'warning' },
		]);
		expect(toast).toMatchObject({
			messageKey: 'pptx.compatibility.odpTextOnlyImport',
			severity: 'warning',
		});
	});

	it('maps EXTERNAL_IMAGE_REFERENCE', () => {
		const toasts = compatibilityWarningToasts([
			{ code: 'EXTERNAL_IMAGE_REFERENCE', severity: 'info' },
		]);
		expect(toasts[0].messageKey).toBe('pptx.compatibility.externalImageReference');
		expect(toasts[0].severity).toBe('info');
	});

	it('maps the embedded font licence codes', () => {
		const toasts = compatibilityWarningToasts([
			{ code: 'EMBEDDED_FONT_RESTRICTED', severity: 'warning' },
			{ code: 'EMBEDDED_FONT_NOT_EMBEDDABLE', severity: 'warning' },
		]);
		expect(toasts.map((toast) => toast.messageKey)).toStrictEqual([
			'pptx.compatibility.embeddedFontRestricted',
			'pptx.compatibility.embeddedFontNotEmbeddable',
		]);
	});

	// The graphic-frame limitation codes used to fall through to the generic message,
	// which shows the raw code to the user.
	it.each([
		['PARTIAL_OLE_SUPPORT', 'pptx.compatibility.partialOleSupport'],
		['PARTIAL_INK_SUPPORT', 'pptx.compatibility.partialInkSupport'],
		['UNSUPPORTED_GRAPHIC_FRAME', 'pptx.compatibility.unsupportedGraphicFrame'],
		['SAVE_SLIDE_JUMP_TARGET_MISSING', 'pptx.compatibility.saveSlideJumpTargetMissing'],
		['SAVE_SHAPE_ADJUSTMENT_INVALID_GUIDE', 'pptx.compatibility.saveShapeAdjustmentInvalid'],
	])('maps %s to its own message', (code, messageKey) => {
		const [toast] = compatibilityWarningToasts([{ code, severity: 'info' }]);
		expect(toast.messageKey).toBe(messageKey);
		expect(toast.params).toBeUndefined();
	});

	it('dedupes identical codes, keeping the first severity', () => {
		const toasts = compatibilityWarningToasts([
			{ code: 'SAVE_ELEMENT_SKIPPED', severity: 'warning', elementId: 'a' },
			{ code: 'SAVE_ELEMENT_SKIPPED', severity: 'info', elementId: 'b' },
			{ code: 'SAVE_ELEMENT_SKIPPED', severity: 'warning', elementId: 'c' },
		]);
		expect(toasts).toHaveLength(1);
		expect(toasts[0].severity).toBe('warning');
	});

	it('falls back to the generic key with a code param for an unknown code', () => {
		const toasts = compatibilityWarningToasts([{ code: 'SOME_FUTURE_CODE', severity: 'warning' }]);
		expect(toasts[0].messageKey).toBe('pptx.compatibility.generic');
		expect(toasts[0].params).toStrictEqual({ code: 'SOME_FUTURE_CODE' });
	});

	it('returns one toast per distinct code, preserving first-seen order', () => {
		const toasts = compatibilityWarningToasts([
			{ code: 'UNMODELLED_SLIDE_MARKUP', severity: 'info' },
			{ code: 'EXTERNAL_IMAGE_REFERENCE', severity: 'warning' },
			{ code: 'UNMODELLED_SLIDE_MARKUP', severity: 'info' },
		]);
		expect(toasts.map((t) => t.code)).toStrictEqual([
			'UNMODELLED_SLIDE_MARKUP',
			'EXTERNAL_IMAGE_REFERENCE',
		]);
	});

	it('returns an empty list for no warnings', () => {
		expect(compatibilityWarningToasts([])).toStrictEqual([]);
	});

	it('maps the lowercase-hyphen group-depth-exceeded code', () => {
		const toasts = compatibilityWarningToasts([
			{ code: 'group-depth-exceeded', severity: 'warning' },
		]);
		expect(toasts[0].messageKey).toBe('pptx.compatibility.groupDepthExceeded');
	});
});

describe('objects of a shared deck whose data did not arrive', () => {
	const lost = (code: string, place?: object) =>
		({ code, severity: 'warning', message: JSON.stringify(place), place }) as never;

	it('says which picture had not arrived when it was saved', () => {
		const [toast] = compatibilityWarningToasts([
			lost('SAVE_PICTURE_MISSING', { slide: 2, name: 'Picture 3' }),
		]);

		expect(toast).toMatchObject({
			messageKey: 'pptx.compatibility.savePictureMissing',
			details: [
				{ key: 'pptx.compatibility.objectOnSlide', params: { number: '2', name: 'Picture 3' } },
			],
		});
	});

	it('names each of them under one message', () => {
		const code = 'SAVE_SHARED_PART_LEFT_OUT';
		const toasts = compatibilityWarningToasts([
			lost(code, { slide: 2, name: 'Chart 1' }),
			lost(code, { slide: 3, name: 'Film', tooLarge: true }),
			lost(code, { slide: 4 }),
			lost(code, { slide: 5, isSound: true }),
			lost(code, { slide: 6, isLayout: true, tooLarge: true }),
		]);

		expect(toasts).toHaveLength(1);
		expect(toasts[0]).toMatchObject({
			messageKey: 'pptx.compatibility.saveSharedPartLeftOut',
			details: [
				{ key: 'pptx.compatibility.objectOnSlide', params: { number: '2', name: 'Chart 1' } },
				{ key: 'pptx.compatibility.objectOnSlideTooLarge', params: { number: '3', name: 'Film' } },
				{ key: 'pptx.compare.slideNumber', params: { number: '4', name: '' } },
				{ key: 'pptx.compatibility.soundOnSlide', params: { number: '5', name: '' } },
				{ key: 'pptx.compatibility.layoutOnSlide', params: { number: '6', name: '' } },
			],
		});
	});

	it('names an object once, whatever it lacks', () => {
		const code = 'COLLABORATION_MEDIA_WITHHELD';
		const [toast] = compatibilityWarningToasts([
			lost(code, { slide: 2, name: 'Film', tooLarge: true }),
			lost(code, { slide: 2, name: 'Film', tooLarge: true }),
		]);
		expect(toast?.details).toHaveLength(1);
		expect(roomNotices([toast!])).toStrictEqual([toast]);
		expect(roomNotices(compatibilityWarningToasts([lost('SAVE_X')]))).toStrictEqual([]);
	});

	it('lists all of them again when one more is missing', () => {
		const code = 'COLLABORATION_PART_MISSING';
		const notice = createRemoteValueNotifier();
		const first = lost(code, { slide: 1, name: 'Chart 1' });
		const second = lost(code, { slide: 2, name: 'Object 1' });

		expect(notice([{ id: 's1', warnings: [first] }])).toMatchObject({
			messageKey: 'pptx.compatibility.collaborationPartMissing',
			details: [{ params: { name: 'Chart 1' } }],
		});
		expect(notice([{ id: 's1', warnings: [first] }])).toBeUndefined();
		expect(
			notice([
				{ id: 's1', warnings: [first] },
				{ id: 's2', warnings: [second] },
			]),
		).toMatchObject({
			details: [{ params: { name: 'Chart 1' } }, { params: { name: 'Object 1' } }],
		});
	});
});

describe('createRemoteValueNotifier', () => {
	const rejected = (elementId: string) => ({
		code: 'COLLABORATION_REMOTE_VALUE_REJECTED',
		severity: 'warning' as const,
		message: 'left out',
		elementId,
	});

	it('gives a translated toast once per rejection a peer caused', () => {
		const notice = createRemoteValueNotifier();
		expect(notice([{ id: 's1', warnings: [] }])).toBeUndefined();
		const toast = notice([{ id: 's1', warnings: [rejected('a')] }]);
		expect(toast?.messageKey).toBe('pptx.compatibility.collaborationValueRejected');
		expect(toast?.severity).toBe('warning');
		// The same rejection, read again with the next remote change, is not reported again.
		expect(notice([{ id: 's1', warnings: [rejected('a')] }])).toBeUndefined();
		expect(notice([{ id: 's1', warnings: [rejected('a'), rejected('b')] }])?.id).toBe(
			'COLLABORATION_REMOTE_VALUE_REJECTED',
		);
	});

	it('says each time that a change to a shared table was not kept', () => {
		const dropped = (count: number) => ({
			code: 'COLLABORATION_EDIT_DROPPED',
			severity: 'warning' as const,
			message: `not kept (${count})`,
			slideId: 's1',
			elementId: 'table',
		});
		const notice = createRemoteValueNotifier();
		const key = 'pptx.compatibility.collaborationEditDropped';
		expect(notice([{ id: 's1', warnings: [dropped(1)] }])?.messageKey).toBe(key);
		expect(notice([{ id: 's1', warnings: [dropped(1)] }])).toBeUndefined();
		expect(notice([{ id: 's1', warnings: [dropped(2)] }])?.messageKey).toBe(key);
	});

	it('keeps a second kind of notice for the next time it is asked', () => {
		const notice = createRemoteValueNotifier();
		const other = { ...rejected('b'), code: 'COLLABORATION_MEDIA_WITHHELD' };
		const slides = [{ id: 's1', warnings: [rejected('a'), other] }];
		expect(notice(slides)?.code).toBe('COLLABORATION_REMOTE_VALUE_REJECTED');
		expect(notice(slides)?.code).toBe('COLLABORATION_MEDIA_WITHHELD');
		expect(notice(slides)).toBeUndefined();
	});

	it('says that a file could not be read from its storage', () => {
		const code = 'COLLABORATION_MEDIA_UNREADABLE';
		const toast = createRemoteValueNotifier()([
			{ id: 's1', warnings: [{ code, severity: 'warning', message: 'unread', elementId: 'a' }] },
		]);
		expect(toast?.messageKey).toBe('pptx.compatibility.collaborationMediaUnreadable');
	});
});

describe('takeSaveWarningToasts', () => {
	const lost = (code: string) => ({ code, severity: 'warning', scope: 'save' }) as const;

	it('gives each code a save lost once per deck, and nothing of the load', () => {
		const deck = {};
		const first = new Uint8Array(1);
		rememberSaveWarnings(deck, first, [
			lost('SAVE_UNREAD_PART_KEPT'),
			lost('SAVE_UNREAD_PART_KEPT'),
			{ code: 'OPTIONAL_PART_NOT_READ', severity: 'warning', scope: 'slide' },
			{ code: 'PLACEHOLDER_TYPE_CANONICALIZED', severity: 'info', scope: 'save' },
		]);
		expect(takeSaveWarningToasts(first)).toMatchObject([
			{ messageKey: 'pptx.compatibility.saveUnreadPartKept' },
		]);
		expect(takeSaveWarningToasts(first)).toEqual([]);

		const second = new Uint8Array(1);
		rememberSaveWarnings(deck, second, [
			lost('SAVE_UNREAD_PART_KEPT'),
			lost('SAVE_ELEMENT_SKIPPED'),
		]);
		expect(takeSaveWarningToasts(second).map(({ code }) => code)).toEqual(['SAVE_ELEMENT_SKIPPED']);

		const other = new Uint8Array(1);
		rememberSaveWarnings({}, other, [lost('SAVE_ELEMENT_SKIPPED')]);
		expect(takeSaveWarningToasts(other)).toHaveLength(1);
	});

	it('gives a loss with a known code again for another slide, element or part', () => {
		const deck = {};
		const places = [
			{ slideId: 'slide1.xml' },
			{ slideId: 'slide2.xml' },
			{ slideId: 'slide2.xml', elementId: '4' },
			{ xmlPath: 'ppt/notesSlides/notesSlide1.xml' },
		];
		const save = (count: number) => {
			const bytes = new Uint8Array(1);
			const found = places
				.slice(0, count)
				.map((at) => ({ ...lost('SAVE_ELEMENT_SKIPPED'), ...at }));
			rememberSaveWarnings(deck, bytes, found);
			return takeSaveWarningToasts(bytes).length;
		};
		expect([1, 2, 3, 4, 4].map(save)).toEqual([1, 1, 1, 1, 0]);
		// Gone from one save, a loss is new when it comes back.
		expect([0, 1].map(save)).toEqual([0, 1]);
	});

	it('counts the warnings as told only when they are shown', () => {
		const deck = { markCompatibilityWarningsRead: vi.fn() };
		rememberSaveWarnings(deck, new Uint8Array(1), [lost('SAVE_ANIMATION_TRIGGER_REMOVED')]);
		expect(deck.markCompatibilityWarningsRead).not.toHaveBeenCalled();
		const delivered = new Uint8Array(1);
		const told = lost('SAVE_ANIMATION_TRIGGER_REMOVED');
		rememberSaveWarnings(deck, delivered, [told]);
		expect(takeSaveWarningToasts(delivered)).toHaveLength(1);
		expect(deck.markCompatibilityWarningsRead).toHaveBeenCalledExactlyOnceWith([told]);
	});

	it('gives nothing for bytes that no save recorded', () => {
		expect(takeSaveWarningToasts(new Uint8Array(1))).toEqual([]);
	});
});
