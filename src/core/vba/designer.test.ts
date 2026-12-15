import { readVbaProject as readCodecProject } from '@christophervr/ole2/vba';
import { it, expect } from 'vitest';
import { readVbaProjectBin, readVbaProject } from './index';
import { buildFormWorkbook, formProject } from './test-support/form-workbook';

function load(bytes: Uint8Array) {
	const read = readVbaProjectBin(bytes, { host: 'excel' });
	if (read.status !== 'ok') throw new Error(read.status);
	return read.project;
}

it('reads a desktop Excel designer in storage order with geometry in points', () => {
	const bytes = formProject({ modal: true });
	const project = load(bytes);
	const form = project.userForm('mainform')!;
	expect(form).toMatchObject({ name: 'MainForm', caption: 'Contact details', showModal: true });
	expect(form.width).toBeCloseTo(226, 1);
	expect(form.height).toBeCloseTo(144, 1);
	expect(form.controls.map((c) => [c.kind, c.name, c.tabIndex])).toEqual([
		['Label', 'Prompt', 0],
		['TextBox', 'Entry', 1],
		['CheckBox', 'Confirmed', 2],
		['CommandButton', 'Submit', 3],
	]);
	expect(form.controls[1]?.left).toBeCloseTo(16, 1);
	expect(form.controls[1]?.width).toBeCloseTo(193, 1);
	expect(project.changed).toBe(false);
	expect(project.toBytes()).toEqual(bytes);
	expect(project.userForm('ThisWorkbook')).toBeUndefined();
	expect(project.userForm('Unknown')).toBeUndefined();
});

it('keeps the original site and object streams on a source edit and follows a designer rename', () => {
	const bytes = formProject();
	const project = load(bytes);
	const design = project.userForm('MainForm');
	project.setModuleCode('MainForm', "' comment");
	project.renameModule('MainForm', 'Greeting');
	const saved = project.toBytes();
	const reopened = load(saved);
	expect(reopened.userForm('MainForm')).toBeUndefined();
	expect(reopened.userForm('Greeting')).toEqual({ ...design, name: 'Greeting' });
	const data = (bin: Uint8Array) =>
		readCodecProject(bin)
			.preserved.filter((e) => e.path[1] === 'f' || e.path[1] === 'o')
			.map((e) => e.data);
	expect(data(saved)).toEqual(data(bytes));
});

// Control streams from two blank, code-free designs saved by desktop Excel.
it('exposes choice and numeric metadata without editing the original streams', () => {
	const choices = {
		f:
			'00042000080c000c0600000006000000007d00008f1f0000f21400000000000000000000000006000000f00000000086' +
			'010000002400e501000006000080010000005800000000001b005069636b75700000610100006101000000002000e501' +
			'000004000080020000005400000001001b0053686970670c00006101000000002400e501000007000080030000004c00' +
			'000002001c00457870726573730061010000f604000000002400e5010000060000800400000030000000030018004369' +
			'74696573000061010000d208000000002400e501000007000080050000004400000004001900436f756e74727900290f' +
			'0000d208000000002400e5010000080000800600000030000000050019004361727269657273290f0000ae0c0000',
		o:
			'00023c004601c080010000000f0000801200008005000000010000800700008008000080a50900007b02000031000000' +
			'5069636b2075700044656c6976657279000214003100000006000080000200005461686f6d610000000238004601c080' +
			'010000000f0000801200008005000000010000800400008008000080a50900007b020000300000005368697044656c69' +
			'76657279000214003100000006000080000200005461686f6d610000000230004601c080000000000f00008012000080' +
			'060000000100008007000080670c00008305000031000000457870726573730000021400710000000600008000020300' +
			'5461686f6d61000000021400600101800000000003020000670c00004508000000021400310000000600008000020000' +
			'5461686f6d6100000002280041014580000000001b48802c0301020009000080670c00007b0200004175737472616c69' +
			'61000000000214003100000006000080000200005461686f6d61000000021400400105800000000007010200670c0000' +
			'7b020000000214003100000006000080000200005461686f6d610000',
	};
	const numbers = {
		f:
			'00042000080c000c0400000004000000007d00008f1f0000f21400000000000000000000000004000000a80000000084' +
			'010000002800e501000009000080010000002400000000001000486569676874426f7813a160a70100001a0100000000' +
			'2400e501000008000080020000002800000001002f005175616e74697479e4060000a701000000002400e50100000600' +
			'0080030000001400000002001000416d6f756e740005c2020000fe07000000002400e501000008000080040000001400' +
			'000003002f0050726f67726573734508000045080000',
		o:
			'00022000e80c0000fcffffff2c0000000900000002000000000000007b020000f604000000022400e8380000c8000000' +
			'3200000090000000030000001500000001000000891000007b0200000002100008080000ffffffffcb01000096030000' +
			'0002100008200000ffffffffcb010000f7080000',
	};
	const controls = (streams: typeof choices) => {
		const bytes = formProject({ streams, code: '' });
		const project = load(bytes);
		const form = project.userForm('MainForm');
		expect(project.toBytes()).toEqual(bytes);
		return form?.controls;
	};
	expect(controls(choices)).toMatchObject([
		{ kind: 'OptionButton', groupName: 'Delivery', value: true },
		{ kind: 'OptionButton', groupName: 'Delivery', value: false },
		{ kind: 'ToggleButton', value: true },
		{ kind: 'ListBox', name: 'Cities' },
		{ kind: 'ComboBox', value: 'Australia', style: 0 },
		{ kind: 'ComboBox', style: 2 },
	]);
	expect(controls(numbers)).toMatchObject([
		{ kind: 'SpinButton', min: -4, max: 44, value: 9 },
		{ kind: 'ScrollBar', min: 200, max: 50, value: 144, largeChange: 21 },
		{ kind: 'SpinButton', value: 0 },
		{ kind: 'ScrollBar', value: 0 },
	]);
});

it('returns no data from locked projects', () => {
	const bytes = formProject({ locked: true });
	const project = load(bytes);
	expect(project.locked).toBe(true);
	expect(project.userForm('MainForm')).toBeUndefined();
	expect(project.toBytes()).toEqual(bytes);
});

it('opens a reusable workbook with a visible modeless form and only an explicit entry point', async () => {
	const read = await readVbaProject(await buildFormWorkbook());
	if (read.status !== 'ok') throw new Error(read.status);
	expect(read.project.macros().map((m) => m.qualifiedName)).toEqual(['Module1.ShowForm']);
	expect(read.project.userForm('MainForm')).toMatchObject({
		caption: 'Contact details',
		showModal: false,
		controls: [
			{ name: 'Prompt', caption: 'Name', enabled: true },
			{ name: 'Entry', value: 'Guest' },
			{ name: 'Confirmed', caption: 'Ready', value: false, visible: true },
			{ name: 'Submit', caption: 'Save' },
		],
	});
	expect(read.project.module('MainForm')?.code).toContain(
		'Worksheets(1).Range("B2").Value = Me.Entry.Value',
	);
});
