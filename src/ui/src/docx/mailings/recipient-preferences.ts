import { localPreference } from '../../dialog/local-preference';

export const RECIPIENT_DELIMITERS = [
	{ value: 'auto', label: 'Automatic' },
	{ value: ',', label: 'Comma' },
	{ value: ';', label: 'Semicolon' },
	{ value: '\t', label: 'Tab' },
] as const;

export type RecipientCsvDelimiter = (typeof RECIPIENT_DELIMITERS)[number]['value'];
export const DEFAULT_RECIPIENT_DELIMITER = 'auto';

const preference = localPreference(
	'ooxml.docx.recipientCsvDelimiter',
	(value): RecipientCsvDelimiter =>
		RECIPIENT_DELIMITERS.find((choice) => choice.value === value)?.value ??
		DEFAULT_RECIPIENT_DELIMITER,
);

export const readRecipientDelimiter = preference.get;
export function writeRecipientDelimiter(value: unknown): void {
	const choice = RECIPIENT_DELIMITERS.find((item) => item.value === value);
	if (choice) preference.set(choice.value);
}
