// Picture Format > Compress Pictures: Word's dialog. Loaded on first use (lazy-dialog.ts), so its
// strings live here and not in the editor's always-loaded dictionaries.
import { checkbox, dialogButton, fieldset } from './dialog-fields';
import {
	createDialogShell,
	dialogActions,
	isDialogOpen,
	localizeDialog,
	onDialogDismiss,
	setDialogOpen,
} from './dialog-shell';
import type { DocumentModel } from 'ooxml-core/docx';
import type { FormatDialog } from './font-dialog';
import type { EditorLocale } from './localization';
import { canvasRasterCodec } from './canvas-raster-codec';
import { pictureOf } from './picture-format-commands';
import { refusalReason } from './picture-image-edit';
import {
	DEFAULT_COMPRESS_PPI,
	compressPictures,
	keepsOriginal,
	outsidePictures,
	pictureTargets,
	planCompression,
	type PictureCompressHost,
} from './picture-compress';

const en = {
	title: 'Compress Pictures',
	onlyThis: 'Apply only to this picture',
	deleteCrop: 'Delete cropped areas of pictures',
	resolution: 'Resolution',
	hd: 'HD (330 ppi)',
	print: 'Print (220 ppi)',
	web: 'Web (150 ppi)',
	email: 'E-mail (96 ppi)',
	plan: 'Pictures that will be compressed: {n}. Left as they are (SVG, EMF, WMF and GIF): {m}.',
	none: 'There is no picture to compress.',
	working: 'Compressing…',
	done: 'Pictures compressed: {n}. Skipped: {m}. Saved: {size}.',
	changed: 'The document changed while the pictures were compressed, so nothing was changed.',
	refused: 'Pictures that cannot be edited: {n}.',
	originals:
		'Pictures that will lose the original kept for Reset Picture: {n}. This cannot be undone once the document is saved and closed.',
} as const;
type Key = keyof typeof en;
const from = (values: string[]): Record<Key, string> =>
	Object.fromEntries(Object.keys(en).map((key, index) => [key, values[index]!])) as Record<
		Key,
		string
	>;
const strings: Record<EditorLocale, Record<Key, string>> = {
	en,
	fr: from([
		'Compresser les images',
		'Appliquer uniquement à cette image',
		'Supprimer les zones rognées des images',
		'Résolution',
		'HD (330 ppp)',
		'Impression (220 ppp)',
		'Web (150 ppp)',
		'Courrier électronique (96 ppp)',
		'Images à compresser : {n}. Laissées telles quelles (SVG, EMF, WMF et GIF) : {m}.',
		'Il n’y a aucune image à compresser.',
		'Compression en cours…',
		'Images compressées : {n}. Ignorées : {m}. Économisé : {size}.',
		'Le document a changé pendant la compression, rien n’a été modifié.',
		'Images non modifiables : {n}.',
		'Images qui perdront l’original conservé pour Rétablir l’image : {n}. Cette action est irréversible une fois le document enregistré et fermé.',
	]),
	de: from([
		'Bilder komprimieren',
		'Nur auf dieses Bild anwenden',
		'Zugeschnittene Bildbereiche löschen',
		'Auflösung',
		'HD (330 ppi)',
		'Drucken (220 ppi)',
		'Web (150 ppi)',
		'E-Mail (96 ppi)',
		'Zu komprimierende Bilder: {n}. Unverändert (SVG, EMF, WMF und GIF): {m}.',
		'Es gibt kein Bild zum Komprimieren.',
		'Wird komprimiert…',
		'Komprimierte Bilder: {n}. Übersprungen: {m}. Eingespart: {size}.',
		'Das Dokument hat sich während der Komprimierung geändert, daher wurde nichts geändert.',
		'Nicht bearbeitbare Bilder: {n}.',
		'Bilder, die das für „Bild zurücksetzen“ aufbewahrte Original verlieren: {n}. Nach dem Speichern und Schließen des Dokuments lässt sich das nicht mehr rückgängig machen.',
	]),
	es: from([
		'Comprimir imágenes',
		'Aplicar solo a esta imagen',
		'Eliminar las áreas recortadas de las imágenes',
		'Resolución',
		'HD (330 ppp)',
		'Impresión (220 ppp)',
		'Web (150 ppp)',
		'Correo electrónico (96 ppp)',
		'Imágenes que se comprimirán: {n}. Sin cambios (SVG, EMF, WMF y GIF): {m}.',
		'No hay ninguna imagen que comprimir.',
		'Comprimiendo…',
		'Imágenes comprimidas: {n}. Omitidas: {m}. Ahorrado: {size}.',
		'El documento cambió durante la compresión, por lo que no se modificó nada.',
		'Imágenes que no se pueden editar: {n}.',
		'Imágenes que perderán el original conservado para Restablecer imagen: {n}. No se puede deshacer una vez guardado y cerrado el documento.',
	]),
	'zh-CN': from([
		'压缩图片',
		'仅应用于此图片',
		'删除图片的裁剪区域',
		'分辨率',
		'高清 (330 ppi)',
		'打印 (220 ppi)',
		'网页 (150 ppi)',
		'电子邮件 (96 ppi)',
		'将压缩的图片：{n}。保持原样（SVG、EMF、WMF 和 GIF）：{m}。',
		'没有可压缩的图片。',
		'正在压缩…',
		'已压缩的图片：{n}。已跳过：{m}。节省：{size}。',
		'压缩期间文档已更改，因此未做任何更改。',
		'无法编辑的图片：{n}。',
		'将失去为“重设图片”保留的原图的图片：{n}。文档保存并关闭后将无法撤消。',
	]),
	ja: from([
		'画像の圧縮',
		'この図のみに適用する',
		'画像のトリミング部分を削除する',
		'解像度',
		'HD (330 ppi)',
		'印刷用 (220 ppi)',
		'Web (150 ppi)',
		'電子メール用 (96 ppi)',
		'圧縮する図: {n}。そのまま残す図 (SVG、EMF、WMF、GIF): {m}。',
		'圧縮する図がありません。',
		'圧縮しています…',
		'圧縮した図: {n}。スキップ: {m}。削減サイズ: {size}。',
		'図の圧縮中に文書が変更されたため、何も変更されませんでした。',
		'編集できない図: {n}。',
		'図のリセット用に保持されている元の画像が失われる図: {n}。文書を保存して閉じると元に戻せません。',
	]),
	ko: from([
		'그림 압축',
		'이 그림에만 적용',
		'그림의 잘린 영역 삭제',
		'해상도',
		'HD(330ppi)',
		'인쇄(220ppi)',
		'웹(150ppi)',
		'전자 메일(96ppi)',
		'압축할 그림: {n}. 그대로 두는 그림(SVG, EMF, WMF, GIF): {m}.',
		'압축할 그림이 없습니다.',
		'압축하는 중…',
		'압축한 그림: {n}. 건너뜀: {m}. 절약: {size}.',
		'그림을 압축하는 동안 문서가 변경되어 아무것도 변경하지 않았습니다.',
		'편집할 수 없는 그림: {n}.',
		'그림 원래대로용으로 보관한 원본을 잃게 되는 그림: {n}. 문서를 저장하고 닫으면 실행 취소할 수 없습니다.',
	]),
};

const PRESETS: [number, Key][] = [
	[330, 'hd'],
	[220, 'print'],
	[150, 'web'],
	[96, 'email'],
];

const fill = (text: string, values: Record<string, string | number>) =>
	text.replace(/\{(\w+)\}/g, (_, name: string) => String(values[name] ?? ''));

export interface PictureCompressDialogHost extends PictureCompressHost {
	canEdit(): boolean;
	protection(): DocumentModel['protection'];
	locale(): EditorLocale;
	restoreFocus(): void;
}

export function createPictureCompressDialog(host: PictureCompressDialogHost): FormatDialog {
	const element = createDialogShell(en.title, 'dve-format-dialog dve-picture-compress-dialog');
	const only = checkbox(en.onlyThis);
	const crop = checkbox(en.deleteCrop);
	const radios = PRESETS.map(([ppi, key]) => {
		const wrapper = document.createElement('label');
		wrapper.className = 'dve-dialog-check';
		const input = document.createElement('input');
		input.type = 'radio';
		input.name = 'dve-compress-ppi';
		input.value = String(ppi);
		const text = document.createElement('span');
		wrapper.append(input, text);
		return { ppi, key, input, text, wrapper };
	});
	const legend = fieldset(en.resolution, ...radios.map(({ wrapper }) => wrapper));
	const status = document.createElement('p');
	status.className = 'dve-dialog-note';
	status.setAttribute('role', 'status');
	const cancel = dialogButton('Cancel');
	const ok = dialogButton('OK', true);
	const content = [only.wrapper, crop.wrapper, legend, status, dialogActions(cancel, ok)];
	let running: AbortController | undefined;
	let finished = false;
	const t = () => strings[host.locale()];
	const label = () => {
		const text = t();
		(element as unknown as { heading: string }).heading = text.title;
		only.input.setAttribute('aria-label', text.onlyThis);
		only.wrapper.lastElementChild!.textContent = text.onlyThis;
		crop.input.setAttribute('aria-label', text.deleteCrop);
		crop.wrapper.lastElementChild!.textContent = text.deleteCrop;
		legend.firstElementChild!.textContent = text.resolution;
		for (const { key, input, text: span } of radios) {
			span.textContent = text[key];
			input.setAttribute('aria-label', text[key]);
		}
	};
	/** How many pictures the user may not edit, and why. */
	const refusal = (count: number) =>
		count
			? ` ${fill(t().refused, { n: count })} ${refusalReason(host.protection(), host.locale())}`
			: '';
	/** A run on the whole document is one on its body, which stores every header, note and box. */
	const covered = () => (only.input.checked ? undefined : host.document?.view()) ?? host.view();
	const plan = () => {
		const view = covered();
		const own = view && planCompression(view, pictureTargets(view, only.input.checked));
		const outside = view && outsidePictures(host, view, only.input.checked);
		const suitable = (own?.compress.length ?? 0) + (outside?.compress.length ?? 0);
		const left = (own?.unsuitable ?? 0) + (outside?.unsuitable ?? 0);
		const denied = (own?.refused ?? 0) + (outside?.refused ?? 0);
		const originals = [
			...(own?.compress ?? []).map(({ node }) => pictureOf(node)),
			...(outside?.compress ?? []),
		].filter(keepsOriginal).length;
		status.textContent =
			suitable + left + denied
				? fill(t().plan, { n: suitable, m: left }) +
					(originals ? ` ${fill(t().originals, { n: originals })}` : '') +
					refusal(denied)
				: t().none;
		ok.disabled = !suitable;
	};
	const hide = () => {
		finished = false;
		running?.abort();
		running = undefined;
		setDialogOpen(element, false);
		element.replaceChildren();
		host.restoreFocus();
	};
	const submit = async () => {
		if (finished) return hide();
		if (running || !host.canEdit()) return;
		// Its text is written from the document, so an open story editor would show the old pictures.
		if (!only.input.checked) host.document?.closeStory();
		const view = covered();
		if (!view) return;
		const controller = (running = new AbortController());
		const choice = {
			ppi: Number(radios.find(({ input }) => input.checked)?.input.value ?? DEFAULT_COMPRESS_PPI),
			onlyThisPicture: only.input.checked,
			deleteCroppedAreas: crop.input.checked,
		};
		const targets = pictureTargets(view, choice.onlyThisPicture);
		ok.disabled = true;
		status.textContent = t().working;
		only.input.disabled = crop.input.disabled = true;
		for (const { input } of radios) input.disabled = true;
		let report: Awaited<ReturnType<typeof compressPictures>>;
		try {
			report = await compressPictures(
				{ ...host, codec: canvasRasterCodec },
				view,
				targets,
				choice,
				controller.signal,
			);
		} catch (cause) {
			report = { compressed: 0, skipped: targets.length, refused: 0, bytesSaved: 0 };
			report.error = cause instanceof Error ? cause : new Error(String(cause));
		}
		// Closed meanwhile, and perhaps opened again for another run.
		if (running !== controller) return;
		running = undefined;
		if (report.aborted) {
			status.textContent = t().changed;
			ok.disabled = false;
			return;
		}
		const kb = new Intl.NumberFormat(host.locale(), { maximumFractionDigits: 1 });
		const size =
			report.bytesSaved >= 1048576
				? `${kb.format(report.bytesSaved / 1048576)} MB`
				: `${kb.format(report.bytesSaved / 1024)} KB`;
		status.textContent =
			fill(t().done, { n: report.compressed, m: report.skipped, size }) +
			refusal(report.refused) +
			(report.error ? ` ${report.error.message}` : '');
		// The result stays on screen until OK closes the dialog.
		finished = true;
		ok.disabled = false;
	};
	cancel.addEventListener('click', hide);
	ok.addEventListener('click', () => void submit());
	only.input.addEventListener('change', plan);
	onDialogDismiss(element, hide);
	return {
		element,
		close: hide,
		setLocale() {},
		get isOpen() {
			return isDialogOpen(element);
		},
		open() {
			if (!host.canEdit()) return;
			element.replaceChildren(...content);
			label();
			localizeDialog(element, host.locale());
			(element as unknown as { heading: string }).heading = t().title;
			only.input.disabled = crop.input.disabled = false;
			for (const { input } of radios) input.disabled = false;
			only.input.checked = true;
			crop.input.checked = true;
			for (const { ppi, input } of radios) input.checked = ppi === DEFAULT_COMPRESS_PPI;
			plan();
			setDialogOpen(element, true);
			(ok.disabled ? cancel : ok).focus();
		},
	};
}
