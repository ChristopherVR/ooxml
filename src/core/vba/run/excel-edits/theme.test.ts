import { expect, it } from 'vitest';
import { runInBook } from './test-book';

it('numbers the theme colors as Excel does, where Dark1 is white', async () => {
	// Recorded from Excel 16 for ThemeColor 1 to 4: Interior.Color and Font.Color.
	const { lines } = await runInBook(
		`Dim i As Long
For i = 1 To 2
Cells(i, 1).Interior.ThemeColor = i
Cells(i, 1).Font.ThemeColor = i
Debug.Print Cells(i, 1).Interior.Color & " " & Cells(i, 1).Font.Color & " " & Cells(i, 1).Font.ThemeColor
Next
Debug.Print Range("Z1").Interior.ThemeColor`,
	);
	expect(lines).toEqual(['16777215 16777215 1', '0 0 2', '0']);
});
