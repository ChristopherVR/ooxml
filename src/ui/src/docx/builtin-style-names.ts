/**
 * The names a localized Word shows for its built-in styles. A file stores the English name
 * (`heading 1`, `Quote`) whatever the language of the Word that saved it, and Word's French,
 * German, Spanish and Chinese interfaces list those styles under their own names ("Titre 1",
 * "Überschrift 1"). Only the shown name changes: styles are still applied, saved and matched by
 * their stored name and id.
 */
import { styleDisplayName, type StyleMetadata } from 'ooxml-core/docx';
import type { EditorLocale } from './localization';

type Names = Readonly<Record<string, string>>;

/** `heading 1` to `heading 9` (and the like) as `prefix N`. */
const numbered = (english: string, prefix: string): Names =>
	Object.fromEntries(
		Array.from({ length: 9 }, (_, index) => [`${english} ${index + 1}`, `${prefix} ${index + 1}`]),
	);

const NAMES: Readonly<Partial<Record<EditorLocale, Names>>> = {
	fr: {
		normal: 'Normal',
		'no spacing': 'Sans interligne',
		title: 'Titre',
		subtitle: 'Sous-titre',
		...numbered('heading', 'Titre'),
		'subtle emphasis': 'Emphase pâle',
		emphasis: 'Accentuation',
		'intense emphasis': 'Emphase intense',
		strong: 'Élevé',
		quote: 'Citation',
		'intense quote': 'Citation intense',
		'subtle reference': 'Référence pâle',
		'intense reference': 'Référence intense',
		'book title': 'Titre du livre',
		'list paragraph': 'Paragraphe de liste',
		header: 'En-tête',
		footer: 'Pied de page',
		caption: 'Légende',
		hyperlink: 'Lien hypertexte',
		'footnote text': 'Note de bas de page',
		'toc heading': 'En-tête de table des matières',
		...numbered('toc', 'TM'),
		'table grid': 'Grille du tableau',
	},
	de: {
		normal: 'Standard',
		'no spacing': 'Kein Leerraum',
		title: 'Titel',
		subtitle: 'Untertitel',
		...numbered('heading', 'Überschrift'),
		'subtle emphasis': 'Schwache Hervorhebung',
		emphasis: 'Hervorhebung',
		'intense emphasis': 'Intensive Hervorhebung',
		strong: 'Fett',
		quote: 'Zitat',
		'intense quote': 'Intensives Zitat',
		'subtle reference': 'Schwacher Verweis',
		'intense reference': 'Intensiver Verweis',
		'book title': 'Buchtitel',
		'list paragraph': 'Listenabsatz',
		header: 'Kopfzeile',
		footer: 'Fußzeile',
		caption: 'Beschriftung',
		hyperlink: 'Hyperlink',
		'footnote text': 'Fußnotentext',
		'toc heading': 'Inhaltsverzeichnisüberschrift',
		...numbered('toc', 'Verzeichnis'),
		'table grid': 'Tabellenraster',
	},
	es: {
		normal: 'Normal',
		'no spacing': 'Sin espaciado',
		title: 'Título',
		subtitle: 'Subtítulo',
		...numbered('heading', 'Título'),
		'subtle emphasis': 'Énfasis sutil',
		emphasis: 'Énfasis',
		'intense emphasis': 'Énfasis intenso',
		strong: 'Texto en negrita',
		quote: 'Cita',
		'intense quote': 'Cita destacada',
		'subtle reference': 'Referencia sutil',
		'intense reference': 'Referencia intensa',
		'book title': 'Título del libro',
		'list paragraph': 'Párrafo de lista',
		header: 'Encabezado',
		footer: 'Pie de página',
		caption: 'Descripción',
		hyperlink: 'Hipervínculo',
		'footnote text': 'Texto nota pie',
		...numbered('toc', 'TDC'),
		'table grid': 'Tabla con cuadrícula',
	},
	'zh-CN': {
		normal: '正文',
		'no spacing': '无间隔',
		title: '标题',
		subtitle: '副标题',
		...numbered('heading', '标题'),
		'subtle emphasis': '不明显强调',
		emphasis: '强调',
		'intense emphasis': '明显强调',
		strong: '要点',
		quote: '引用',
		'intense quote': '明显引用',
		'subtle reference': '不明显参考',
		'intense reference': '明显参考',
		'book title': '书籍标题',
		'list paragraph': '列表段落',
		header: '页眉',
		footer: '页脚',
		caption: '题注',
		hyperlink: '超链接',
		'footnote text': '脚注文本',
		...numbered('toc', '目录'),
		'table grid': '网格型',
	},
	ja: {
		normal: '標準',
		'no spacing': '行間詰め',
		title: '表題',
		subtitle: '副題',
		...numbered('heading', '見出し'),
		'subtle emphasis': '斜体',
		emphasis: '強調斜体',
		'intense emphasis': '強調斜体 2',
		strong: '強調太字',
		quote: '引用文',
		'intense quote': '引用文 2',
		'subtle reference': '参照',
		'intense reference': '参照 2',
		'book title': '書名',
		'list paragraph': 'リスト段落',
		header: 'ヘッダー',
		footer: 'フッター',
		caption: '図表番号',
		hyperlink: 'ハイパーリンク',
		'footnote text': '脚注文字列',
		'toc heading': '目次の見出し',
		...numbered('toc', '目次'),
		'table grid': '表 (格子)',
	},
	ko: {
		normal: '표준',
		'no spacing': '간격 없음',
		title: '제목',
		subtitle: '부제',
		...numbered('heading', '제목'),
		'subtle emphasis': '약한 강조',
		emphasis: '강조',
		'intense emphasis': '강한 강조',
		strong: '굵은 텍스트',
		quote: '인용',
		'intense quote': '강한 인용',
		'subtle reference': '약한 참조',
		'intense reference': '강한 참조',
		'book title': '책 제목',
		'list paragraph': '목록 단락',
		header: '머리글',
		footer: '바닥글',
		caption: '캡션',
		hyperlink: '하이퍼링크',
		'footnote text': '각주 텍스트',
		'toc heading': '목차 제목',
		...numbered('toc', '목차'),
		'table grid': '표 구분선',
	},
};

/**
 * The localized name of a built-in style (one not marked `w:customStyle`) in `locale`, without
 * its aliases; undefined for any other style, or when `locale` has no name for it.
 */
export function builtinStyleLabel(
	style: Pick<StyleMetadata, 'id' | 'name' | 'customStyle'>,
	locale: EditorLocale,
): string | undefined {
	return style.customStyle ? undefined : NAMES[locale]?.[(style.name || style.id).toLowerCase()];
}

/**
 * The name Word shows for `style` in `locale`: the localized name of a built-in style, then its
 * aliases; any other style keeps `styleDisplayName`.
 */
export function localizedStyleName(
	style: Pick<StyleMetadata, 'id' | 'name' | 'aliases' | 'customStyle'>,
	locale: EditorLocale,
): string {
	const localized = builtinStyleLabel(style, locale);
	if (!localized) return styleDisplayName(style);
	return style.aliases ? `${localized},${style.aliases}` : localized;
}
