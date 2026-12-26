import { describe, expect, it } from 'vitest';
import type { PptxSlide } from 'ooxml-core/pptx';

import { buildRecordRibbon, RECORD_COMMAND_GROUPS } from './ribbon-record-commands';
import { ribbonGroupViews, SLIDE_SHOW_COMMAND_GROUPS } from './ribbon-slide-show-commands';

const t = (key: string) => `t:${key}`;
const box = { x: 0, y: 0, width: 1, height: 1 };

describe('record ribbon model', () => {
	it('translates the four groups and disables the unsupported placeholders', () => {
		const groups = buildRecordRibbon(t);
		expect(groups.map((group) => group.id)).toStrictEqual(
			RECORD_COMMAND_GROUPS.map((group) => group.id),
		);
		const commands = groups.flatMap((group) => group.commands);
		expect(commands).toHaveLength(6);
		expect(
			commands.filter((command) => command.disabled).map((command) => command.id),
		).toStrictEqual([
			'record.camera.cameo',
			'record.manage.clear',
			'record.manage.reset',
			'record.help.learnMore',
		]);
		expect(commands.find((command) => command.id === 'record.record.fromBeginning')).toStrictEqual({
			id: 'record.record.fromBeginning',
			label: 't:pptx.slideShow.fromBeginning',
			icon: 'video',
		});
		for (const group of groups) {
			for (const command of group.commands) {
				expect(command.id.startsWith(`${group.id}.`)).toBeTruthy();
			}
		}
	});

	it('turns a catalogue tooltip key into the command ScreenTip', () => {
		const [start] = ribbonGroupViews(t, SLIDE_SHOW_COMMAND_GROUPS);
		expect(start!.commands[0]).toMatchObject({
			id: 'slideShow.startSlideShow.fromBeginning',
			title: 't:pptx.slideShow.fromBeginningTooltip',
		});
	});

	it('enables Cameo and Clear Recording when the editable deck has a usable scope', () => {
		const slides: PptxSlide[] = [
			{ id: 'first', rId: 'rId1', slideNumber: 1, elements: [] },
			{
				id: 'second',
				rId: 'rId2',
				slideNumber: 2,
				elements: [],
				transition: { type: 'fade', advanceAfterMs: 700 },
			},
		];
		const target = {
			slides,
			slideIndex: 0,
			canvasSize: { width: 800, height: 600 },
			insert: () => {},
		};
		const disabled = (commitSlides?: () => void) =>
			buildRecordRibbon(t, { ...target, commitSlides })
				.flatMap((group) => group.commands)
				.filter((command) => command.disabled)
				.map((command) => command.id);
		expect(disabled()).toContain('record.manage.clear');
		expect(disabled(() => {})).toStrictEqual(['record.manage.reset', 'record.help.learnMore']);
	});

	it('enables Clear Recording for a narration without a timing, not for an inserted sound', () => {
		const isOffered = (isNarration: boolean) =>
			buildRecordRibbon(t, {
				slides: [
					{
						id: 'one',
						rId: 'rId1',
						slideNumber: 1,
						elements: [{ id: 's', type: 'media', mediaType: 'audio', ...box, isNarration }],
					},
				],
				slideIndex: 0,
				canvasSize: { width: 800, height: 600 },
				insert: () => {},
				commitSlides: () => {},
			})
				.flatMap((group) => group.commands)
				.find((command) => command.id === 'record.manage.clear')?.disabled !== true;
		expect([isOffered(true), isOffered(false)]).toStrictEqual([true, false]);
	});

	it('disables recording where the presentation is only read', () => {
		const disabled = buildRecordRibbon(t, undefined, false)
			.flatMap((group) => group.commands)
			.filter((command) => command.disabled)
			.map((command) => command.id);
		expect(disabled).toContain('record.record.fromBeginning');
		expect(disabled).toContain('record.record.fromCurrent');
	});
});
