// @vitest-environment jsdom
import { beforeAll, describe, expect, it } from 'vitest';
import type { RibbonControl, RibbonTab } from 'ooxml-core/xlsx/ui';
import { allCommands } from '../commands';
import { registerSheetIcons } from '../commands/register-icons';
import { hasRibbonIcon } from './icons';
import { GROUP_ICONS } from './overflow';
import { commandTabs } from './tabs';

beforeAll(registerSheetIcons);

const tabs: RibbonTab[] = commandTabs();
const commands = new Map(allCommands().map((command) => [command.id, command]));

/** Every icon name a control or its command asks for, with where it is used. */
function iconsOf(control: RibbonControl, at: string, out: [string, string][]): void {
	const c = control as RibbonControl & {
		icon?: string;
		command?: string;
		controls?: RibbonControl[];
		items?: unknown;
		menu?: unknown;
	};
	if (c.icon) out.push([c.icon, `${at} ${c.command ?? ''}`]);
	const command = c.command ? commands.get(c.command) : undefined;
	if (command?.icon) out.push([command.icon, `${at} ${command.id}`]);
	for (const child of c.controls ?? []) iconsOf(child, at, out);
	for (const list of [c.items, c.menu])
		if (Array.isArray(list))
			for (const item of list as { icon?: string; command?: string }[]) {
				if (item.icon) out.push([item.icon, `${at} ${item.command ?? ''}`]);
				const sub = item.command ? commands.get(item.command) : undefined;
				if (sub?.icon) out.push([sub.icon, `${at} ${sub.id}`]);
			}
}

describe('Excel ribbon icons', () => {
	it('registers every icon a ribbon control or its command names', () => {
		const used: [string, string][] = [];
		for (const tab of tabs)
			for (const group of tab.groups)
				for (const control of group.controls) iconsOf(control, `${tab.id}/${group.id}`, used);
		const missing = used.filter(([icon]) => !hasRibbonIcon(icon));
		expect(missing).toEqual([]);
	});

	it('draws an icon on every large button', () => {
		const bare: string[] = [];
		const visit = (control: RibbonControl, at: string) => {
			const c = control as RibbonControl & {
				size?: string;
				icon?: string;
				command?: string;
				controls?: RibbonControl[];
			};
			for (const child of c.controls ?? []) visit(child, at);
			if (c.size !== 'large' || !['button', 'split', 'menu'].includes(c.kind)) return;
			const icon = c.icon ?? (c.command ? commands.get(c.command)?.icon : undefined);
			if (!icon || !hasRibbonIcon(icon)) bare.push(`${at} ${c.command ?? ''}`);
		};
		for (const tab of tabs)
			for (const group of tab.groups)
				for (const control of group.controls) visit(control, `${tab.id}/${group.id}`);
		expect(bare).toEqual([]);
	});

	it('gives every ribbon group an icon for when it folds', () => {
		const labels = new Set(tabs.flatMap((tab) => tab.groups.map((group) => group.label)));
		const missing = [...labels].filter((label) => !GROUP_ICONS[label]);
		expect(missing).toEqual([]);
	});
});
