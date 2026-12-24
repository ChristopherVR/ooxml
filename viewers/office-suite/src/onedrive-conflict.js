// Loaded with the first conflict: no screen needs it before.
import { askOfficeSaveConflict } from 'ooxml-ui/files';
import { displayLanguage } from './settings.js';

/**
 * The shared save conflict dialog. Resolves with 'copy', 'latest', 'cancel', or `{ choices }` with
 * a version for each overlap, as a host's own `resolveConflict` does.
 */
export async function askConflict({ doc, conflict, choices, previous }, { client, label }) {
	const { cloud } = doc;
	const answer = await askOfficeSaveConflict(
		{
			conflict,
			fileName: doc.name,
			mine: doc.bytes,
			opened: { file: cloud.file, bytes: cloud.baseline },
			canCopy: Boolean(client?.saveCopy),
			canReload: true,
			keeps: 'library',
			...(choices ? { choices } : {}),
		},
		{ locale: displayLanguage().lang, provider: label, previous },
	);
	return answer.action === 'choose' ? { choices: answer.choices } : answer.action;
}
