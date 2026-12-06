/**
 * The Chart Styles, Change Colors and Quick Layout galleries of the Chart Design tab. The keys are
 * the English labels and label templates of the shared gallery data (`../../chart/design-galleries`).
 */
export const enChartGalleries = {
	'Chart Styles': 'Chart Styles',
	'Change Colors': 'Change Colors',
	'Quick Layout': 'Quick Layout',
	Colorful: 'Colorful',
	Monochromatic: 'Monochromatic',
	'Colorful Palette {n}': 'Colorful Palette {n}',
	'Monochromatic Palette {n}': 'Monochromatic Palette {n}',
	'Layout {n}': 'Layout {n}',
	Monochrome: 'Monochrome',
	'Colorful Light': 'Colorful Light',
	'Colorful Dark': 'Colorful Dark',
	'Muted Dark': 'Muted Dark',
	Pastel: 'Pastel',
} as const;

export type ChartGalleryStrings = Record<keyof typeof enChartGalleries, string>;

export const frChartGalleries: ChartGalleryStrings = {
	'Chart Styles': 'Styles de graphique',
	'Change Colors': 'Modifier les couleurs',
	'Quick Layout': 'Disposition rapide',
	Colorful: 'Coloré',
	Monochromatic: 'Monochrome',
	'Colorful Palette {n}': 'Palette colorée {n}',
	'Monochromatic Palette {n}': 'Palette monochrome {n}',
	'Layout {n}': 'Disposition {n}',
	Monochrome: 'Monochrome',
	'Colorful Light': 'Coloré clair',
	'Colorful Dark': 'Coloré foncé',
	'Muted Dark': 'Sombre atténué',
	Pastel: 'Pastel',
};

export const deChartGalleries: ChartGalleryStrings = {
	'Chart Styles': 'Diagrammformatvorlagen',
	'Change Colors': 'Farben ändern',
	'Quick Layout': 'Schnelllayout',
	Colorful: 'Bunt',
	Monochromatic: 'Einfarbig',
	'Colorful Palette {n}': 'Bunte Palette {n}',
	'Monochromatic Palette {n}': 'Einfarbige Palette {n}',
	'Layout {n}': 'Layout {n}',
	Monochrome: 'Monochrom',
	'Colorful Light': 'Bunt hell',
	'Colorful Dark': 'Bunt dunkel',
	'Muted Dark': 'Gedämpft dunkel',
	Pastel: 'Pastell',
};

export const esChartGalleries: ChartGalleryStrings = {
	'Chart Styles': 'Estilos de gráfico',
	'Change Colors': 'Cambiar colores',
	'Quick Layout': 'Diseño rápido',
	Colorful: 'Multicolor',
	Monochromatic: 'Monocromático',
	'Colorful Palette {n}': 'Paleta multicolor {n}',
	'Monochromatic Palette {n}': 'Paleta monocromática {n}',
	'Layout {n}': 'Diseño {n}',
	Monochrome: 'Monocromo',
	'Colorful Light': 'Multicolor claro',
	'Colorful Dark': 'Multicolor oscuro',
	'Muted Dark': 'Oscuro atenuado',
	Pastel: 'Pastel',
};

export const zhChartGalleries: ChartGalleryStrings = {
	'Chart Styles': '图表样式',
	'Change Colors': '更改颜色',
	'Quick Layout': '快速布局',
	Colorful: '彩色',
	Monochromatic: '单色',
	'Colorful Palette {n}': '彩色调色板 {n}',
	'Monochromatic Palette {n}': '单色调色板 {n}',
	'Layout {n}': '布局 {n}',
	Monochrome: '单色',
	'Colorful Light': '彩色浅色',
	'Colorful Dark': '彩色深色',
	'Muted Dark': '柔和深色',
	Pastel: '粉彩',
};
