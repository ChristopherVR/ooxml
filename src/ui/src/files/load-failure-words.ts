import { normalizeOfficeLocale, type OfficeLocale } from 'ooxml-core/i18n';
import type { OfficeCloudFilesLabels } from './cloud-files-labels';

type LoadFailureWords = Pick<OfficeCloudFilesLabels, 'retry' | 'unavailable'>;

/**
 * What `<office-ui-open-places>` says when the browser's code cannot be loaded. The other words load
 * on demand, so they can be missing at that moment; these come with the element.
 */
export const LOAD_FAILURE_WORDS: Readonly<Record<OfficeLocale, LoadFailureWords>> = {
	en: {
		retry: 'Try again',
		unavailable: 'Your files could not be shown. Check your connection.',
	},
	de: {
		retry: 'Erneut versuchen',
		unavailable: 'Ihre Dateien konnten nicht angezeigt werden. Überprüfen Sie Ihre Verbindung.',
	},
	es: {
		retry: 'Reintentar',
		unavailable: 'No se pudieron mostrar sus archivos. Compruebe la conexión.',
	},
	fr: {
		retry: 'Réessayer',
		unavailable: 'Impossible d’afficher vos fichiers. Vérifiez votre connexion.',
	},
	ja: {
		retry: '再試行',
		unavailable: 'ファイルを表示できませんでした。接続を確認してください。',
	},
	ko: {
		retry: '다시 시도',
		unavailable: '파일을 표시할 수 없습니다. 연결을 확인하세요.',
	},
	'zh-CN': {
		retry: '重试',
		unavailable: '无法显示你的文件。请检查网络连接。',
	},
};

/** The words of a language tag; English when it has none here. */
export const loadFailureWords = (locale: string | undefined): LoadFailureWords =>
	LOAD_FAILURE_WORDS[normalizeOfficeLocale(locale)];
