import {
	createVbaProject,
	createVbaModule,
	writeVbaProject,
	encodeVbaText,
	encryptVbaData,
	readVbaProtection,
} from '@christophervr/ole2/vba';
import { setVbaProjectInPackage } from '../../opc/vba';

// Excel 16 saved this blank designer with four built-in controls. Only
// the two control streams and the frame are needed, without an Office file,
// project metadata, machine paths or any source code from an external file.
const frame =
	'VERSION 5.00\r\nBegin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} MainForm \r\n   Caption         =   "Contact details"\r\n   ClientHeight    =   2880\r\n   ClientLeft      =   110\r\n   ClientTop       =   450\r\n   ClientWidth     =   4520\r\n   StartUpPosition =   1  \'CenterOwner\r\n   TypeInfoVer     =   4\r\nEnd\r\n';
const sites =
	'00042000080c000c0400000004000000007d0000251f0000d81300000000000000000000000004000000ac000000008401dd00002800f5010000060000800100000032000000300000000000150050726f6d7074000034020000ee01000000002400e501000005000080020000003c00000001001700456e7472797f0000340200006904000000002800e501000009000080030000004c00000002001a00436f6e6669726d6564b705b7340200008b08000000002400e5010000060000800400000030000000030011005375626d697400005d1100003b0d0000';
const controls =
	'0002140028000000040000804e616d65ce18000034020000000214003100000006000080000200005461686f6d6100000002200001014080000000001b48802c05000080991a00000803000047756573747f0000000214003100000006000080000200005461686f6d610000000230004601c080000000000f00008012000080040000000100008005000080290f00007b020000300586dd52656164797f0000000214003100000006000080000200005461686f6d610000000214002800000004000080536176654d0b00004f030000000214007100000006000080000203005461686f6d610000';

function bytes(hex: string): Uint8Array {
	return Uint8Array.from(hex.match(/../g)!, (n) => Number.parseInt(n, 16));
}

export function formProject(
	options: {
		locked?: boolean;
		modal?: boolean;
		code?: string;
		main?: string;
		streams?: { f: string; o: string };
	} = {},
) {
	const name = 'MainForm';
	const project = createVbaProject({ host: 'excel' });
	project.modules.push({
		...createVbaModule({
			kind: 'class',
			name,
			code:
				options.code ??
				'Private Sub Submit_Click()\r\nWorksheets(1).Range("B2").Value = Me.Entry.Value\r\nMe.Hide\r\nEnd Sub\r\n',
		}),
		kind: 'designer',
	});
	project.modules.push(
		createVbaModule({
			kind: 'procedural',
			name: 'Module1',
			code: options.main ?? 'Public Sub ShowForm()\r\nMainForm.Show\r\nEnd Sub\r\n',
		}),
	);
	project.preserved.push(
		{ path: [name] },
		{ path: [name, 'f'], data: bytes(options.streams?.f ?? sites) },
		{ path: [name, 'o'], data: bytes(options.streams?.o ?? controls) },
		{
			path: [name, '\u0003VBFrame'],
			data: encodeVbaText(
				options.modal ? frame : frame.replace('End\r\n', '   ShowModal = 0\r\nEnd\r\n'),
				1252,
			),
		},
	);
	if (options.locked) {
		const { cmg, dpb } = project.protection;
		const gc = encryptVbaData(Uint8Array.of(0), project.projectId, 0x30);
		project.protection = readVbaProtection(cmg, dpb, gc);
	}
	return writeVbaProject(project);
}

/** The caller must opt into execution and invoke ShowForm explicitly. */
export async function buildFormWorkbook(
	options: Parameters<typeof formProject>[0] = {},
): Promise<Uint8Array> {
	const { createWorkbook, saveXlsx } = await import('../../xlsx');
	const book = createWorkbook({ sheets: ['Sheet1'] });
	book.codeName = 'ThisWorkbook';
	book.sheets[0]!.codeName = 'Sheet1';
	return (await setVbaProjectInPackage(await saveXlsx(book), formProject(options))).bytes;
}
