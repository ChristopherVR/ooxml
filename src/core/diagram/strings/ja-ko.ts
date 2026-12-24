// The Japanese and Korean strings of the shared SmartArt UI (see ./index.ts), apart from the other
// locales' so only `ooxml-core/i18n/japanese-korean` and Excel's own dictionaries carry them.
// Terms checked against Microsoft's published Japanese and Korean terms, 2026-12-24
// (docs/shared/japanese-korean-terms.md); not read by a native speaker.
import type { DiagramUiStrings as UiStrings } from './en';
import type { GalleryStrings } from './gallery';
import { galleryStrings } from './gallery-templates';
import { ja } from './ja';
import { ko } from './ko';

const galleryJa: GalleryStrings = galleryStrings({
	changeColors: '色の変更',
	smartArtStyles: 'SmartArt のスタイル',
	mainScheme: 'ベース カラー',
	colorful: 'カラフル',
	accent: 'アクセント {n}',
	bestMatch: 'ドキュメントに最適なスタイル',
	threeD: '3-D',
	dark1Outline: '枠線 - 濃色 1',
	dark2Outline: '枠線 - 濃色 2',
	dark2Fill: '塗りつぶし - 濃色 2',
	colorful1: 'カラフル - アクセント カラー',
	colorfulRange: 'カラフル - アクセント {from} から {to}',
	coloredOutline: '枠線のみ - アクセント {accent}',
	coloredFill: '塗りつぶし - アクセント {accent}',
	gradientRange: 'グラデーション - アクセント {accent}',
	gradientLoop: 'グラデーション ループ - アクセント {accent}',
	transparentGradientRange: '透過グラデーション - アクセント {accent}',
	styles: {
		simple1: '塗りつぶし (シンプル)',
		simple2: '白枠',
		simple3: '効果 (弱)',
		simple4: '効果 (中)',
		simple5: '効果 (強)',
		'3d1': 'つや出し',
		'3d2': 'はめ込み',
		'3d3': 'マンガ',
		'3d4': 'パウダー',
		'3d5': 'ブロック',
		'3d6': 'フラット',
		'3d7': 'メタリック',
		'3d8': '夕日',
		'3d9': '鳥瞰図',
	},
});

const galleryKo: GalleryStrings = galleryStrings({
	changeColors: '색 변경',
	smartArtStyles: 'SmartArt 스타일',
	mainScheme: '기본 테마 색',
	colorful: '다양한 색상',
	accent: '강조색 {n}',
	bestMatch: '문서에 가장 적합',
	threeD: '3차원',
	dark1Outline: '어둡게 1 윤곽선',
	dark2Outline: '어둡게 2 윤곽선',
	dark2Fill: '어둡게 2 채우기',
	colorful1: '다양한 색상 - 강조색',
	colorfulRange: '다양한 색상 범위 - 강조색 {from}~{to}',
	coloredOutline: '색 윤곽선 - 강조 {accent}',
	coloredFill: '색 채우기 - 강조 {accent}',
	gradientRange: '그라데이션 범위 - 강조 {accent}',
	gradientLoop: '그라데이션 반복 - 강조 {accent}',
	transparentGradientRange: '투명 그라데이션 범위 - 강조 {accent}',
	styles: {
		simple1: '단순 채우기',
		simple2: '흰색 윤곽선',
		simple3: '미세 효과',
		simple4: '보통 효과',
		simple5: '강한 효과',
		'3d1': '광택 처리',
		'3d2': '안쪽 테두리',
		'3d3': '만화',
		'3d4': '분말',
		'3d5': '벽돌 장면',
		'3d6': '평면 장면',
		'3d7': '금속 장면',
		'3d8': '일몰 장면',
		'3d9': '조감도 장면',
	},
});

/** Every SmartArt UI string in Japanese and in Korean. */
export const DIAGRAM_UI_STRINGS_JA: UiStrings & GalleryStrings = { ...ja, ...galleryJa };
export const DIAGRAM_UI_STRINGS_KO: UiStrings & GalleryStrings = { ...ko, ...galleryKo };
