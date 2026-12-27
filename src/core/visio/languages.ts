/** Common proofing languages as Windows language identifiers. */
export const proofingLanguages: readonly { id: number; tag: string; label: string }[] = [
	{ id: 1033, tag: 'en-US', label: 'English (United States)' },
	{ id: 2057, tag: 'en-GB', label: 'English (United Kingdom)' },
	{ id: 3081, tag: 'en-AU', label: 'English (Australia)' },
	{ id: 7177, tag: 'en-ZA', label: 'English (South Africa)' },
	{ id: 1036, tag: 'fr-FR', label: 'French (France)' },
	{ id: 1031, tag: 'de-DE', label: 'German (Germany)' },
	{ id: 3082, tag: 'es-ES', label: 'Spanish (Spain)' },
	{ id: 1040, tag: 'it-IT', label: 'Italian (Italy)' },
	{ id: 1043, tag: 'nl-NL', label: 'Dutch (Netherlands)' },
	{ id: 1078, tag: 'af-ZA', label: 'Afrikaans' },
	{ id: 1046, tag: 'pt-BR', label: 'Portuguese (Brazil)' },
	{ id: 2070, tag: 'pt-PT', label: 'Portuguese (Portugal)' },
	{ id: 1053, tag: 'sv-SE', label: 'Swedish' },
	{ id: 1044, tag: 'nb-NO', label: 'Norwegian (Bokmal)' },
	{ id: 1030, tag: 'da-DK', label: 'Danish' },
	{ id: 1035, tag: 'fi-FI', label: 'Finnish' },
	{ id: 1045, tag: 'pl-PL', label: 'Polish' },
	{ id: 1049, tag: 'ru-RU', label: 'Russian' },
	{ id: 1055, tag: 'tr-TR', label: 'Turkish' },
	{ id: 1032, tag: 'el-GR', label: 'Greek' },
	{ id: 1037, tag: 'he-IL', label: 'Hebrew' },
	{ id: 1025, tag: 'ar-SA', label: 'Arabic (Saudi Arabia)' },
	{ id: 1081, tag: 'hi-IN', label: 'Hindi' },
	{ id: 1041, tag: 'ja-JP', label: 'Japanese' },
	{ id: 1042, tag: 'ko-KR', label: 'Korean' },
	{ id: 2052, tag: 'zh-CN', label: 'Chinese (Simplified)' },
	{ id: 1028, tag: 'zh-TW', label: 'Chinese (Traditional)' },
];

/** Languages the Text dialog does not offer, but whose text breaks its lines in its own way. */
export const lineBreakingLanguages: readonly { id: number; tag: string; label: string }[] = [
	{ id: 3076, tag: 'zh-HK', label: 'Chinese (Hong Kong SAR)' },
	{ id: 5124, tag: 'zh-MO', label: 'Chinese (Macao SAR)' },
	{ id: 4100, tag: 'zh-SG', label: 'Chinese (Singapore)' },
	{ id: 1054, tag: 'th-TH', label: 'Thai' },
];
