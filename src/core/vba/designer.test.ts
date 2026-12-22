import { readVbaProject as readCodecProject } from '@christophervr/ole2/vba';
import { it, expect } from 'vitest';
import { readVbaProjectBin, readVbaProject } from './index';
import {
	buildFormWorkbook,
	choiceStreams,
	formProject,
	rangeStreams,
} from './test-support/form-workbook';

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

it('exposes choice and numeric metadata without editing the original streams', () => {
	const controls = (streams: typeof choiceStreams) => {
		const bytes = formProject({ streams, code: '' });
		const project = load(bytes);
		const form = project.userForm('MainForm');
		expect(project.toBytes()).toEqual(bytes);
		return form?.controls;
	};
	expect(controls(choiceStreams)).toMatchObject([
		{ kind: 'OptionButton', groupName: 'Delivery', value: true },
		{ kind: 'OptionButton', groupName: 'Delivery', value: false },
		{ kind: 'ToggleButton', value: true },
		{ kind: 'ListBox', name: 'Cities' },
		{ kind: 'ComboBox', value: 'Australia', style: 0 },
		{ kind: 'ComboBox', style: 2 },
	]);
	expect(controls(rangeStreams)).toMatchObject([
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
