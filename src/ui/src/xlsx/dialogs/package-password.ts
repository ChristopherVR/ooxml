import type { EditorContext } from 'ooxml-core/xlsx/ui';
import { field, invalid, textInput } from './fields';
import { showDialog, type DialogSpec, type OpenDialog } from './frame';

/** Passwords stay in memory for the current workbook and are never persisted in settings. */
export function packagePassword(
	ctx: EditorContext,
	saving = false,
	opened?: (open: OpenDialog) => void,
): Promise<string | undefined> {
	const input = textInput(ctx);
	input.type = 'password';
	input.autocomplete = saving ? 'new-password' : 'current-password';
	const again = textInput(ctx);
	again.type = 'password';
	again.autocomplete = 'new-password';
	const spec: DialogSpec<string> = {
		name: saving ? 'encrypt-workbook' : 'open-password',
		heading: saving ? 'Encrypt Workbook' : 'Password required',
		body: [
			field(ctx, 'Password:', input),
			...(saving ? [field(ctx, 'Confirm password:', again)] : []),
		],
		opened: () => input.focus(),
		submit: () => {
			if (!input.value) return invalid(ctx, input, 'Enter a password.');
			if (saving && input.value !== again.value)
				return invalid(ctx, again, 'Confirmation password is not identical.');
			return input.value;
		},
	};
	return showDialog(ctx, spec, opened);
}
