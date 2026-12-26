import { describe, expect, it } from 'vitest';

import { keepCaptions } from '../show-updates';
import { filterVisibleTabs, isActionHidden, TOOLBAR_TABS } from '../toolbar-actions';
import { createCustomizationController } from './customization-controller';
import { resolveCustomization, resolveEffectiveHiddenActions } from './customization-resolve';
import { areCaptionsOn, presentMenuVisibility, toggleCaptions } from './customization-surfaces';
import type { ViewerCustomization } from './customization-types';
import { RIBBON_CONTROL_IDS, RIBBON_GROUP_IDS, RIBBON_GROUPS } from './ribbon-control-ids';
import {
	emptyRibbonTabs,
	isRibbonControlVisible,
	isRibbonGroupVisible,
	RIBBON_SCOPE_ATTR,
	ribbonCustomizationCss,
} from './ribbon-control-visibility';

describe('ribbon control catalogue', () => {
	it('gives every group and control a unique, well-formed id', () => {
		expect(new Set(RIBBON_GROUP_IDS).size).toBe(RIBBON_GROUP_IDS.length);
		expect(new Set(RIBBON_CONTROL_IDS).size).toBe(RIBBON_CONTROL_IDS.length);
		for (const id of RIBBON_GROUP_IDS) {
			expect(id).toMatch(/^[a-zA-Z]+\.[a-zA-Z]+$/u);
		}
		for (const id of RIBBON_CONTROL_IDS) {
			expect(id).toMatch(/^[a-zA-Z]+\.[a-zA-Z]+\.[a-zA-Z]+(?:-[a-zA-Z]+)*$/u);
		}
		for (const group of RIBBON_GROUPS) {
			expect(group.label.length).toBeGreaterThan(0);
			expect(group.controls.length).toBeGreaterThan(0);
		}
	});

	it('keeps the SmartArt Arrange strip ids distinct from Home menu rows', () => {
		expect(RIBBON_CONTROL_IDS).toContain('smartArtFormat.arrange.align');
		expect(RIBBON_CONTROL_IDS).toContain('home.arrange.align-left');
		expect(RIBBON_CONTROL_IDS).not.toContain('smartArtFormat.arrange.align-left');
	});
});

describe('ribbon group / control customisation', () => {
	it('hides the menu arrow of a split button with the button', () => {
		const css = ribbonCustomizationCss(
			resolveCustomization({ ribbon: { hiddenButtons: ['review.ink.hideInk'] } }),
		);
		expect(css).toContain('[data-ribbon-control="review.ink.hideInk"]');
		expect(css).toContain('[data-ribbon-control="review.ink.hideInk#menu"]');
	});

	it('counts a menu row as hidden with the split button it is reached from', () => {
		const resolved = resolveCustomization({ ribbon: { hiddenButtons: ['review.ink.hideInk'] } });
		expect(isRibbonControlVisible(resolved, 'review.ink.deleteAll')).toBe(false);
		expect(isRibbonControlVisible(resolveCustomization({}), 'review.ink.deleteAll')).toBe(true);
	});

	it('splits hiddenButtons into toolbar actions and catalogued controls', () => {
		const resolved = resolveCustomization({
			ribbon: {
				hiddenTabs: ['draw', 'chartDesign'],
				hiddenGroups: ['home.font'],
				hiddenButtons: ['share', 'home.paragraph.bullets', 'mergeShapes'],
			},
		});
		expect(resolved.hiddenActions.has('share')).toBeTruthy();
		expect(resolved.hiddenActions.has('draw')).toBeTruthy();
		expect(resolved.hiddenContextualTabs.has('chartDesign')).toBeTruthy();
		expect(resolved.hiddenActions.has('chartDesign' as never)).toBeFalsy();
		expect(resolved.hiddenRibbonGroups.has('home.font')).toBeTruthy();
		expect(resolved.hiddenRibbonControls.has('home.paragraph.bullets')).toBeTruthy();
		// The legacy button id and its catalogued control hide together.
		expect(resolved.hiddenRibbonControls.has('home.arrange.mergeShapes')).toBeTruthy();
		expect(isRibbonGroupVisible(resolved, 'home.font')).toBeFalsy();
		expect(isRibbonControlVisible(resolved, 'home.font.bold')).toBeFalsy();
		expect(isRibbonControlVisible(resolved, 'home.paragraph.bullets')).toBeFalsy();
		expect(isRibbonControlVisible(resolved, 'home.paragraph.numbering')).toBeTruthy();
	});

	it('hides a catalogued control through its legacy toolbar id too', () => {
		const resolved = resolveCustomization({ ribbon: { hiddenButtons: ['home.arrange.crop'] } });
		expect(resolved.hiddenActions.has('crop')).toBeTruthy();
	});

	it('scopes a SmartArt Arrange customization to the reused controls in that group', () => {
		const resolved = resolveCustomization({
			ribbon: { hiddenButtons: ['smartArtFormat.arrange.bringForward'] },
		});
		expect(isRibbonControlVisible(resolved, 'home.arrange.bringForward')).toBeTruthy();
		expect(isRibbonControlVisible(resolved, 'smartArtFormat.arrange.bringForward')).toBeFalsy();
		const css = ribbonCustomizationCss(resolved, 'viewer');
		expect(css).toContain(
			`[${RIBBON_SCOPE_ATTR}="viewer"] [data-ribbon-group="smartArtFormat.arrange"] [data-ribbon-control="home.arrange.bringForward"]`,
		);
	});

	it('builds one scoped stylesheet, and nothing when nothing is hidden', () => {
		expect(ribbonCustomizationCss(resolveCustomization(undefined), 'v1')).toBe('');
		const css = ribbonCustomizationCss(
			resolveCustomization({
				ribbon: { hiddenGroups: ['insert.media'], hiddenButtons: ['view.show.ruler'] },
			}),
			'v1',
		);
		expect(css).toContain(`[${RIBBON_SCOPE_ATTR}="v1"] [data-ribbon-group="insert.media"]`);
		expect(css).toContain(`[${RIBBON_SCOPE_ATTR}="v1"] [data-ribbon-control="view.show.ruler"]`);
		expect(css).toContain('display: none !important');
	});

	it('keeps the deprecated insert.text.field alias hiding Date & Time and Slide Number', () => {
		const resolved = resolveCustomization({ ribbon: { hiddenButtons: ['insert.text.field'] } });
		const css = ribbonCustomizationCss(resolved);
		for (const id of ['insert.text.field', 'insert.text.dateTime', 'insert.text.slideNumber']) {
			expect(css).toContain(`[data-ribbon-control="${id}"]`);
		}
		expect(isRibbonControlVisible(resolved, 'insert.text.dateTime')).toBeFalsy();
		expect(isRibbonControlVisible(resolved, 'insert.text.slideNumber')).toBeFalsy();
		expect(isRibbonControlVisible(resolved, 'insert.text.textBox')).toBeTruthy();
	});

	it('keeps the old Arrange group and Align control ids working', () => {
		const group = resolveCustomization({ ribbon: { hiddenGroups: ['home.arrange'] } });
		expect(isRibbonControlVisible(group, 'home.drawing.arrange')).toBe(false);
		expect(isRibbonControlVisible(group, 'home.drawing.selectionPane')).toBe(false);
		expect(ribbonCustomizationCss(group)).toContain('[data-ribbon-control="home.arrange.group"]');

		const align = resolveCustomization({ ribbon: { hiddenButtons: ['home.arrange.align'] } });
		expect(isRibbonControlVisible(align, 'home.arrange.align-left')).toBe(false);
		expect(isRibbonControlVisible(align, 'home.arrange.distribute-vertical')).toBe(false);
		expect(isRibbonControlVisible(align, 'home.arrange.group')).toBe(true);

		const row = resolveCustomization({ ribbon: { hiddenButtons: ['home.arrange.align-left'] } });
		expect(isRibbonControlVisible(row, 'home.arrange.align-left')).toBe(false);
		expect(isRibbonControlVisible(row, 'home.arrange.align-center')).toBe(true);
	});

	it('ignores ids and scopes that are not catalogued or not safe', () => {
		const resolved = resolveCustomization({
			ribbon: { hiddenGroups: ['home.font"]{} body{' as never] },
		});
		expect(ribbonCustomizationCss(resolved)).toBe('');
		const css = ribbonCustomizationCss(
			resolveCustomization({ ribbon: { hiddenGroups: ['home.font'] } }),
			'bad"scope',
		);
		expect(css.startsWith('[data-ribbon-group="home.font"]')).toBeTruthy();
	});

	it('exposes group and control helpers on the controller', () => {
		const controller = createCustomizationController();
		controller.api.hideRibbonGroup('home.editing');
		controller.api.hideRibbonControl('home.font.italic');
		controller.api.hideToolbarButton('home.font.bold');
		controller.api.hideRibbonTab('pictureFormat');
		const resolved = controller.getResolved();
		expect(resolved.hiddenRibbonGroups.has('home.editing')).toBeTruthy();
		expect(resolved.hiddenRibbonControls.has('home.font.italic')).toBeTruthy();
		expect(resolved.hiddenRibbonControls.has('home.font.bold')).toBeTruthy();
		expect(resolved.hiddenContextualTabs.has('pictureFormat')).toBeTruthy();
		controller.api.showRibbonGroup('home.editing');
		controller.api.showRibbonControl('home.font.italic');
		expect(controller.getResolved().hiddenRibbonGroups.size).toBe(0);
		expect(controller.api.getCustomization().ribbon?.hiddenButtons).toStrictEqual([
			'home.font.bold',
		]);
	});
});

describe('ribbon tabs without a command', () => {
	const groupsOf = (tab: string) => RIBBON_GROUPS.filter((group) => group.tab === tab);
	const rowTabs = (ribbon: ViewerCustomization['ribbon']) =>
		filterVisibleTabs(
			TOOLBAR_TABS,
			resolveEffectiveHiddenActions(resolveCustomization({ ribbon })),
		).map((tab) => tab.id);

	it('hides a tab once every group in it is hidden, and shows it when one comes back', () => {
		const controller = createCustomizationController();
		const shown = () =>
			filterVisibleTabs(TOOLBAR_TABS, resolveEffectiveHiddenActions(controller.getResolved())).some(
				(tab) => tab.id === 'design',
			);
		const groups = groupsOf('design').map((group) => group.id);
		for (const group of groups.slice(1)) controller.api.hideRibbonGroup(group);
		expect(shown()).toBe(true);
		controller.api.hideRibbonGroup(groups[0]!);
		expect(shown()).toBe(false);
		controller.api.showRibbonGroup(groups[2]!);
		expect(shown()).toBe(true);
	});

	it('hides a tab whose commands are hidden one by one, but not while one is left', () => {
		const controls = groupsOf('help').flatMap((group) => group.controls.map(({ id }) => id));
		expect(rowTabs({ hiddenButtons: controls })).not.toContain('help');
		expect(rowTabs({ hiddenButtons: controls.slice(1) })).toContain('help');
	});

	it('does not wait for ids that only stand for other controls', () => {
		const home = groupsOf('home')
			.map((group) => group.id)
			.filter((id) => id !== 'home.arrange');
		expect(rowTabs({ hiddenGroups: home })).not.toContain('home');
		const insert = groupsOf('insert').flatMap((group) => group.controls.map(({ id }) => id));
		expect(
			rowTabs({ hiddenButtons: insert.filter((id) => id !== 'insert.text.field') }),
		).not.toContain('insert');
	});

	it('hides a contextual tab, whose Arrange group must be hidden as a group', () => {
		const groups = groupsOf('shapeFormat');
		const others = groups.map(({ id }) => id).filter((id) => id !== 'shapeFormat.arrange');
		const arrange = groups.find(({ id }) => id === 'shapeFormat.arrange')!;
		const byControl = resolveCustomization({
			ribbon: { hiddenGroups: others, hiddenButtons: arrange.controls.map(({ id }) => id) },
		});
		expect(byControl.hiddenContextualTabs.has('shapeFormat')).toBe(false);
		const byGroup = resolveCustomization({ ribbon: { hiddenGroups: [...others, arrange.id] } });
		expect(byGroup.hiddenContextualTabs.has('shapeFormat')).toBe(true);
		expect(byGroup.hiddenActions.size).toBe(0);
	});

	it('keeps the Record button when only the Record tab is empty', () => {
		const resolved = resolveCustomization({
			ribbon: { hiddenGroups: groupsOf('record').map((group) => group.id) },
		});
		const hidden = resolveEffectiveHiddenActions(resolved);
		expect(filterVisibleTabs(TOOLBAR_TABS, hidden).map((tab) => tab.id)).not.toContain('record');
		expect(isActionHidden('record', hidden)).toBe(false);
	});

	it('hides Slide Show when a host hides every group of it, Show Options included', () => {
		expect(rowTabs({ hiddenGroups: groupsOf('slideShow').map((group) => group.id) })).not.toContain(
			'slideShow',
		);
	});

	it('removes the command of a feature the host turned off', () => {
		const isVisible = (customization: ViewerCustomization) => {
			const resolved = resolveCustomization(customization);
			return [
				isRibbonControlVisible(resolved, 'design.designer.designIdeas'),
				isRibbonControlVisible(resolved, 'slideShow.setUp.rehearseWithCoach'),
			];
		};
		expect(isVisible({ designer: {}, coach: { enabled: true } })).toEqual([true, true]);
		expect(isVisible({ designer: { enabled: false } })).toEqual([false, true]);
		expect(isVisible({ coach: { enabled: false } })).toEqual([true, false]);
	});

	it('starts no captions once the host turned them off', () => {
		const off = resolveCustomization({ captions: { enabled: false } });
		const isShown = (id: RibbonControlId) => isRibbonControlVisible(off, id);
		expect(isShown('slideShow.captions.subtitles')).toBe(false);
		expect(isShown('slideShow.captions.subtitleSettings')).toBe(false);
		expect(presentMenuVisibility(off).subtitles).toBe(false);
		const properties = { showSubtitles: true };
		expect(areCaptionsOn(properties, off)).toBe(false);
		expect(toggleCaptions(properties, off)).toBe(properties);
		// Hiding the command alone leaves the `J` key and the box in Set Up Slide Show.
		const hidden = resolveCustomization({
			ribbon: { hiddenButtons: ['slideShow.captions.subtitles'] },
		});
		expect(toggleCaptions({}, hidden)).toEqual({ showSubtitles: true });
		expect(areCaptionsOn(properties, hidden)).toBe(true);
	});

	it('leaves captions as they are set when other properties arrive', () => {
		const next = { showType: 'presented' };
		expect(keepCaptions(next, {})).toBe(next);
		expect(keepCaptions(next, { showSubtitles: true })).toEqual({ ...next, showSubtitles: true });
		expect(keepCaptions({ showSubtitles: true }, {})).toEqual({ showSubtitles: false });
	});

	it('shows every tab when nothing is hidden', () => {
		expect(rowTabs(undefined)).toEqual(TOOLBAR_TABS.map((tab) => tab.id));
		expect(emptyRibbonTabs(resolveCustomization(undefined))).toEqual([]);
	});
});
