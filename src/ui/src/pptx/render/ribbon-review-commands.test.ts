import { describe, expect, it } from 'vitest';

import { RIBBON_CONTROL_CATALOG } from './customization';
import { buildReviewRibbon } from './ribbon-review-commands';

describe('review command contract', () => {
	it('assigns every command to a customization group, including Language and Ink', () => {
		const groups = buildReviewRibbon((key) => key, { editable: true, spellCheck: false });
		expect(groups).toHaveLength(7);
		for (const group of groups) {
			for (const command of group.commands) {
				expect(command.id.startsWith(`${group.id}.`)).toBeTruthy();
			}
		}
		expect(RIBBON_CONTROL_CATALOG.review.language.controls.language).toBe('Language');
	});

	it('keeps read-only proofing and inspection available while guarding mutations', () => {
		const commands = buildReviewRibbon((key) => key, {
			editable: false,
			spellCheck: true,
			canAccessibility: true,
			canLanguage: true,
			canCompare: true,
			canComments: true,
		}).flatMap((group) => group.commands);
		expect(commands.find((command) => command.id === 'review.proofing.spelling')).toMatchObject({
			pressed: true,
			disabled: false,
		});
		expect(
			commands.find((command) => command.id === 'review.compare.compare')?.disabled,
		).toBeTruthy();
		expect(
			commands.find((command) => command.id === 'review.accessibility.check')?.disabled,
		).toBeFalsy();
	});

	it('enables Thesaurus and Translate, and turns Spelling into a dialog, with a host service', () => {
		const command = (id: string, proofing = {}) =>
			buildReviewRibbon((key) => key, { editable: true, spellCheck: true, proofing })
				.flatMap((group) => group.commands)
				.find((entry) => entry.id === id)!;
		expect(command('review.proofing.thesaurus')).toMatchObject({
			disabled: true,
			title: 'Your host did not configure this proofing service.',
		});
		const proofing = {
			spelling: { check: async () => ({}) },
			thesaurus: { lookup: async () => [] },
			translation: { languages: [{ code: 'fr', name: 'French' }], translate: async () => '' },
		};
		expect(command('review.proofing.thesaurus', proofing).disabled).toBeFalsy();
		expect(command('review.language.translate', proofing).disabled).toBeFalsy();
		expect(command('review.proofing.spelling', proofing).pressed).toBeUndefined();
	});

	const find = (id: string, state: Partial<Parameters<typeof buildReviewRibbon>[1]>) =>
		buildReviewRibbon((key) => key, { editable: true, spellCheck: false, ...state })
			.flatMap((group) => group.commands)
			.find((entry) => entry.id === id)!;

	it('keeps Mark All as Read disabled, with a plain reason, while the host has read state off', () => {
		expect(find('review.compare.markAllRead', {})).toMatchObject({
			disabled: true,
			title: 'Unread comments are not marked here',
		});
	});

	it('enables Mark All as Read while something is unread, also in a read-only deck', () => {
		const markAll = (unread: number, showBadge = true) =>
			find('review.compare.markAllRead', {
				editable: false,
				commentReadState: { unread, showBadge },
			});
		expect(markAll(0)).toMatchObject({ disabled: true, title: 'There are no unread comments' });
		expect(markAll(0).badge).toBeUndefined();
		// The badge is hidden from assistive technology, so the count is in the description too.
		expect(markAll(3)).toMatchObject({
			badge: 3,
			title: 'Mark every comment in this presentation as read (3)',
		});
		expect(markAll(3).disabled).toBeFalsy();
		expect(markAll(3, false).badge).toBeUndefined();
	});

	it('gives Hide Ink a delete menu only when a binding runs it', () => {
		expect(find('review.ink.hideInk', {}).menu).toBeUndefined();
		const rows = (editable: boolean, onSlide: boolean, inDeck: boolean) =>
			find('review.ink.hideInk', { editable, ink: { onSlide, inDeck } }).menu!.items;
		expect(rows(true, false, true)).toEqual([
			{
				id: 'review.ink.deleteSlide',
				label: 'Delete All Ink on This Slide',
				disabled: true,
				title: 'There is no ink to delete',
			},
			{ id: 'review.ink.deleteAll', label: 'Delete All Ink in This Presentation' },
		]);
		expect(rows(false, true, true).every((row) => row.disabled)).toBe(true);
	});

	it('leaves the ink rows out that the host hid, and the menu with the last one', () => {
		const menu = (...hidden: string[]) =>
			find('review.ink.hideInk', { ink: { onSlide: true, inDeck: true, hidden: new Set(hidden) } })
				.menu;
		expect(menu('review.ink.deleteAll')!.items.map(({ id }) => id)).toEqual([
			'review.ink.deleteSlide',
		]);
		expect(menu('review.ink.deleteAll', 'review.ink.deleteSlide')).toBeUndefined();
	});
});
