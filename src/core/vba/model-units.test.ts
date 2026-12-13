import {
	createVbaModule,
	createVbaProject,
	encryptVbaData,
	readVbaProtection,
	writeVbaProject,
} from '@christophervr/ole2/vba';
import { describe, expect, it } from 'vitest';
import {
	checkVbaModuleName,
	nextVbaModuleName,
	normalizeVbaCode,
	readVbaProjectBin,
	resolveVbaModelLimits,
	splitVbaModuleSource,
	VbaModelError,
} from './index';

describe('splitVbaModuleSource', () => {
	it('separates the header attributes from the code', () => {
		const source =
			'Attribute VB_Name = "Class1"\r\nAttribute VB_Base = "0{FCFB3D2A}"\r\nAttribute VB_Exposed = False\r\nOption Explicit\r\nAttribute Foo.VB_Description = "x"\r\n';
		const { attributes, code, header } = splitVbaModuleSource(source);
		expect(attributes).toEqual([
			{ name: 'VB_Name', value: 'Class1' },
			{ name: 'VB_Base', value: '0{FCFB3D2A}' },
			{ name: 'VB_Exposed', value: 'False' },
		]);
		expect(code).toBe('Option Explicit\r\nAttribute Foo.VB_Description = "x"\r\n');
		expect(header + code).toBe(source);
	});

	it('takes a source that is only a header, or none', () => {
		expect(splitVbaModuleSource('Attribute VB_Name = "M"')).toMatchObject({ code: '' });
		expect(splitVbaModuleSource('')).toEqual({ header: '', attributes: [], code: '' });
		expect(splitVbaModuleSource('Sub A()\nEnd Sub')).toMatchObject({ header: '', attributes: [] });
	});

	it('reads quoted values with doubled quotes', () => {
		expect(splitVbaModuleSource('Attribute VB_Name = "a""b"\r\n').attributes[0]?.value).toBe('a"b');
	});

	it('reads header lines after a byte order mark and leading blanks, in any case', () => {
		const source = '\ufeff \tattribute vb_Name=M\n\t Attribute\tVB_Base\t= "0"\rSub A()\r\n';
		const { attributes, code, header } = splitVbaModuleSource(source);
		expect(attributes).toEqual([
			{ name: 'vb_Name', value: 'M' },
			{ name: 'VB_Base', value: '0' },
		]);
		expect(code).toBe('Sub A()\r\n');
		expect(header + code).toBe(source);
	});

	it('stops at a blank line or a line of blanks only, and takes a mark on any line', () => {
		expect(splitVbaModuleSource('\r\nAttribute VB_Name = "M"').header).toBe('');
		expect(
			splitVbaModuleSource('Attribute VB_Name = "M"\n\ufeffAttribute VB_Base = "0"').attributes,
		).toHaveLength(2);
		const blanks = '\t'.repeat(200_000);
		expect(splitVbaModuleSource(`Attribute VB_Name = "M"\n${blanks}`)).toMatchObject({
			attributes: [{ name: 'VB_Name', value: 'M' }],
			code: blanks,
		});
	});
});

describe('normalizeVbaCode', () => {
	it('stores CRLF line ends with a final one', () => {
		expect(normalizeVbaCode('a\nb\rc')).toBe('a\r\nb\r\nc\r\n');
		expect(normalizeVbaCode('')).toBe('');
	});
});

describe('module names', () => {
	it('follows VBA rules', () => {
		expect(checkVbaModuleName('')).toBe('empty');
		expect(checkVbaModuleName('Café_2')).toBeUndefined();
		expect(checkVbaModuleName('A B')).toBe('invalid-characters');
		expect(checkVbaModuleName('_A')).toBe('invalid-characters');
		expect(checkVbaModuleName('WITH')).toBe('reserved');
	});

	it('numbers new modules from the first free name', () => {
		expect(nextVbaModuleName('Module', { modules: ['module1', 'Module3'] })).toBe('Module2');
		expect(nextVbaModuleName('Class', {})).toBe('Class1');
	});
});

describe('limits', () => {
	it('refuses limits that are not whole numbers', () => {
		expect(() => resolveVbaModelLimits({ maxModules: -1 })).toThrow(VbaModelError);
		expect(resolveVbaModelLimits({ maxModules: 3 }).maxModules).toBe(3);
	});
});

describe('a locked project', () => {
	function lockedProject(): Uint8Array {
		const project = createVbaProject({ host: 'excel' });
		project.modules.push(
			createVbaModule({ kind: 'procedural', name: 'Module1', code: 'Sub Hidden()\nEnd Sub' }),
		);
		const { cmg, dpb } = project.protection;
		// [MS-OVBA] 2.3.1.17: a visibility state of 0 locks the project for viewing.
		const gc = encryptVbaData(Uint8Array.of(0), project.projectId, 0x30);
		project.protection = readVbaProtection(cmg, dpb, gc);
		return writeVbaProject(project);
	}

	it('shows no module and takes no edit, but lists and runs its macros', () => {
		const read = readVbaProjectBin(lockedProject(), { host: 'excel' });
		if (read.status !== 'ok') throw new Error(read.status);
		const { project } = read;
		expect(project.locked).toBe(true);
		expect(project.protection).toMatchObject({ locked: true, visible: false });
		expect(project.modules()).toEqual([]);
		expect(project.module('Module1')).toBeUndefined();
		expect(project.procedures('Module1')).toEqual([]);
		expect(project.macros().map((macro) => macro.name)).toEqual(['Hidden']);
		expect(project.runnableModules().map((module) => module.name)).toContain('Module1');
		expect(() => project.setModuleCode('Module1', '')).toThrow(/locked/);
		expect(() => project.addModule('standard')).toThrow(/locked/);
	});
});
