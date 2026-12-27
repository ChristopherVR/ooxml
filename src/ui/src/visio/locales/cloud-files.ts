import type { OfficeCloudFilesLabels } from '../../files/cloud-files-labels';
import type { VisioLocale } from '../ribbon-locale';

/** Where Visio's cloud file browser says drawings instead of files, per display language. */
export const VISIO_CLOUD_FILES_LABELS: Readonly<
	Record<VisioLocale, Partial<OfficeCloudFilesLabels>>
> = {
	en: {
		signInText: 'Sign in to open and save your drawings in {provider}.',
		searchPlaceholder: 'Search drawings',
		files: 'Drawings',
		empty: 'There are no drawings here.',
		emptySearch: 'No drawings match your search.',
		unsupported: 'Only .vsdx drawings can be opened here',
	},
	de: {
		signInText: 'Melden Sie sich an, um Ihre Zeichnungen in {provider} zu öffnen und zu speichern.',
		searchPlaceholder: 'Zeichnungen durchsuchen',
		files: 'Zeichnungen',
		empty: 'Hier gibt es keine Zeichnungen.',
		emptySearch: 'Keine Zeichnungen entsprechen Ihrer Suche.',
		unsupported: 'Hier können nur .vsdx-Zeichnungen geöffnet werden',
	},
	es: {
		signInText: 'Inicie sesión para abrir y guardar sus dibujos en {provider}.',
		searchPlaceholder: 'Buscar dibujos',
		files: 'Dibujos',
		empty: 'No hay dibujos aquí.',
		emptySearch: 'Ningún dibujo coincide con la búsqueda.',
		unsupported: 'Aquí solo se pueden abrir dibujos .vsdx',
	},
	fr: {
		signInText: 'Connectez-vous pour ouvrir et enregistrer vos dessins dans {provider}.',
		searchPlaceholder: 'Rechercher des dessins',
		files: 'Dessins',
		empty: 'Aucun dessin ici.',
		emptySearch: 'Aucun dessin ne correspond à votre recherche.',
		unsupported: 'Seuls les dessins .vsdx peuvent être ouverts ici',
	},
	'zh-CN': {
		signInText: '登录后即可在 {provider} 中打开并保存你的绘图。',
		searchPlaceholder: '搜索绘图',
		files: '绘图',
		empty: '此处没有绘图。',
		emptySearch: '没有与搜索匹配的绘图。',
		unsupported: '此处只能打开 .vsdx 绘图',
	},
	ja: {
		signInText: '{provider} で図面を開いて保存するにはサインインしてください。',
		searchPlaceholder: '図面の検索',
		files: '図面',
		empty: 'ここには図面がありません。',
		emptySearch: '検索に一致する図面はありません。',
		unsupported: 'ここで開けるのは .vsdx 図面のみです',
	},
	ko: {
		signInText: '{provider}에서 드로잉을 열고 저장하려면 로그인하세요.',
		searchPlaceholder: '드로잉 검색',
		files: '드로잉',
		empty: '여기에는 드로잉이 없습니다.',
		emptySearch: '검색과 일치하는 드로잉이 없습니다.',
		unsupported: '여기서는 .vsdx 드로잉만 열 수 있습니다',
	},
};
