/**
 * Display strings every product shows when a collaboration session refuses something: an update
 * that stopped sharing (`UpdateRefusedError` of `ooxml-core/collab`) or values a collaborator sent
 * that were left out, or only their text saved, and when a room or a saved file does not have what
 * someone made. Keys are the English text, the `message` of the error, so a product merges them into
 * its own dictionary and translates the message it was given.
 */
import {
	CHANGES_REPLACED_MESSAGE,
	DRAWINGS_AS_TEXT_MESSAGE,
	DRAWINGS_NOT_HERE_MESSAGE,
	LEFT_OUT_MESSAGE,
	LIST_NOT_RECEIVED_MESSAGE,
	LIST_NOT_SHARED_MESSAGE,
	UPDATE_REFUSAL_MESSAGES,
} from '../collab/refusal';
import { normalizeLocale } from './locale';

export type CollabStrings = Record<string, string>;

const { 'too-large': tooLarge, malformed, 'server-rejected': rejected } = UPDATE_REFUSAL_MESSAGES;
const full = UPDATE_REFUSAL_MESSAGES['server-full'];

const en: CollabStrings = Object.fromEntries(
	[
		tooLarge,
		malformed,
		rejected,
		full,
		LEFT_OUT_MESSAGE,
		DRAWINGS_AS_TEXT_MESSAGE,
		DRAWINGS_NOT_HERE_MESSAGE,
		LIST_NOT_SHARED_MESSAGE,
		LIST_NOT_RECEIVED_MESSAGE,
		CHANGES_REPLACED_MESSAGE,
	].map((text) => [text, text]),
);

const fr: CollabStrings = {
	[tooLarge]:
		"Une modification de la session partagée est trop volumineuse pour être appliquée ici. Le partage s'est donc arrêté. Votre copie n'a pas été modifiée.",
	[malformed]:
		"Une modification de la session partagée n'a pas pu être lue. Le partage s'est donc arrêté. Votre copie n'a pas été modifiée.",
	[rejected]:
		"Le serveur a refusé votre dernière modification. Le partage s'est donc arrêté. Votre copie conserve la modification.",
	[full]:
		"Le document partagé a atteint la taille maximale du serveur. Le partage s'est donc arrêté. Votre copie conserve votre dernière modification.",
	[LEFT_OUT_MESSAGE]:
		"Du contenu envoyé par un collaborateur a été ignoré, car il n'est pas autorisé ici, par exemple un lien ou un type de fichier non sécurisé.",
	[DRAWINGS_AS_TEXT_MESSAGE]:
		"Certains dessins ajoutés par d'autres personnes n'ont pas pu être enregistrés. Le fichier enregistré contient leur texte à la place.",
	[DRAWINGS_NOT_HERE_MESSAGE]:
		"Le fichier enregistré ne contient pas ces dessins : {names}. Ils ont été collés avant le partage du document. C'est donc à la personne qui les a collés de l'enregistrer.",
	[LIST_NOT_SHARED_MESSAGE]:
		'Une liste que vous avez créée ne peut pas être partagée, car ce document contient trop de listes ou la liste est trop volumineuse. Les autres personnes voient ses éléments sans puces ni numéros.',
	[LIST_NOT_RECEIVED_MESSAGE]:
		"Certains paragraphes sont dans une liste qui n'a pas pu être partagée. Ils n'ont ni puces ni numéros ici, ni dans un fichier que vous enregistrez.",
	[CHANGES_REPLACED_MESSAGE]:
		"Le document partagé a remplacé celui que vous aviez ouvert. Les modifications faites avant de le rejoindre n'y sont pas.",
};

const de: CollabStrings = {
	[tooLarge]:
		'Eine Änderung aus der freigegebenen Sitzung ist zu groß, um hier übernommen zu werden, daher wurde die Freigabe beendet. Ihre Kopie ist unverändert.',
	[malformed]:
		'Eine Änderung aus der freigegebenen Sitzung konnte nicht gelesen werden, daher wurde die Freigabe beendet. Ihre Kopie ist unverändert.',
	[rejected]:
		'Der Server hat Ihre letzte Änderung abgelehnt, daher wurde die Freigabe beendet. Ihre Kopie behält die Änderung.',
	[full]:
		'Das freigegebene Dokument hat die Größenbeschränkung des Servers erreicht, daher wurde die Freigabe beendet. Ihre Kopie behält Ihre letzte Änderung.',
	[LEFT_OUT_MESSAGE]:
		'Inhalte, die ein Mitbearbeiter gesendet hat, wurden ausgelassen, weil sie hier nicht zulässig sind, etwa ein unsicherer Link oder Dateityp.',
	[DRAWINGS_AS_TEXT_MESSAGE]:
		'Einige Zeichnungen anderer Personen konnten nicht gespeichert werden. Die gespeicherte Datei enthält stattdessen ihren Text.',
	[DRAWINGS_NOT_HERE_MESSAGE]:
		'Diese Zeichnungen fehlen in der gespeicherten Datei: {names}. Sie wurden vor der Freigabe des Dokuments eingefügt, daher muss die Person es speichern, die sie eingefügt hat.',
	[LIST_NOT_SHARED_MESSAGE]:
		'Eine von Ihnen erstellte Liste kann nicht freigegeben werden, weil dieses Dokument zu viele Listen enthält oder die Liste zu groß ist. Andere sehen ihre Einträge ohne Aufzählungszeichen und Nummern.',
	[LIST_NOT_RECEIVED_MESSAGE]:
		'Einige Absätze gehören zu einer Liste, die nicht freigegeben werden konnte. Sie haben hier und in einer von Ihnen gespeicherten Datei keine Aufzählungszeichen oder Nummern.',
	[CHANGES_REPLACED_MESSAGE]:
		'Das freigegebene Dokument hat das Dokument ersetzt, das Sie geöffnet hatten. Änderungen, die Sie vor dem Beitritt vorgenommen haben, sind nicht darin enthalten.',
};

const es: CollabStrings = {
	[tooLarge]:
		'Un cambio de la sesión compartida es demasiado grande para aplicarlo aquí, por lo que se detuvo el uso compartido. Su copia no ha cambiado.',
	[malformed]:
		'No se pudo leer un cambio de la sesión compartida, por lo que se detuvo el uso compartido. Su copia no ha cambiado.',
	[rejected]:
		'El servidor rechazó su último cambio, por lo que se detuvo el uso compartido. Su copia conserva el cambio.',
	[full]:
		'El documento compartido alcanzó el límite de tamaño del servidor, por lo que se detuvo el uso compartido. Su copia conserva su último cambio.',
	[LEFT_OUT_MESSAGE]:
		'Se omitió contenido enviado por un colaborador porque no está permitido aquí, como un vínculo o un tipo de archivo no seguro.',
	[DRAWINGS_AS_TEXT_MESSAGE]:
		'No se pudieron guardar algunos dibujos agregados por otras personas. El archivo guardado contiene su texto en su lugar.',
	[DRAWINGS_NOT_HERE_MESSAGE]:
		'El archivo guardado no contiene estos dibujos: {names}. Se pegaron antes de compartir el documento, por lo que debe guardarlo la persona que los pegó.',
	[LIST_NOT_SHARED_MESSAGE]:
		'No se puede compartir una lista que ha creado, porque este documento tiene demasiadas listas o la lista es demasiado grande. Las demás personas ven sus elementos sin viñetas ni números.',
	[LIST_NOT_RECEIVED_MESSAGE]:
		'Algunos párrafos están en una lista que no se pudo compartir. No tienen viñetas ni números aquí, ni en un archivo que guarde.',
	[CHANGES_REPLACED_MESSAGE]:
		'El documento compartido ha reemplazado al que tenía abierto. Los cambios que hizo antes de unirse no están en él.',
};

const zh: CollabStrings = {
	[tooLarge]: '共享会话中的一项更改太大，无法在此应用，因此共享已停止。你的副本未更改。',
	[malformed]: '无法读取共享会话中的一项更改，因此共享已停止。你的副本未更改。',
	[rejected]: '服务器拒绝了你的最新更改，因此共享已停止。你的副本保留了该更改。',
	[full]: '共享文档已达到服务器的大小限制，因此共享已停止。你的副本保留了你的最新更改。',
	[LEFT_OUT_MESSAGE]: '协作者发送的内容因不允许在此使用（例如不安全的链接或文件类型）而被省略。',
	[DRAWINGS_AS_TEXT_MESSAGE]: '其他人添加的某些绘图无法保存。保存的文件中改为包含其文本。',
	[DRAWINGS_NOT_HERE_MESSAGE]:
		'保存的文件中没有以下绘图：{names}。它们是在文档共享之前粘贴的，因此须由粘贴它们的人保存文档。',
	[LIST_NOT_SHARED_MESSAGE]:
		'你创建的一个列表无法共享，因为此文档的列表过多或该列表过大。其他人看到的列表项没有项目符号或编号。',
	[LIST_NOT_RECEIVED_MESSAGE]:
		'某些段落所在的列表无法共享。它们在此处以及你保存的文件中都没有项目符号或编号。',
	[CHANGES_REPLACED_MESSAGE]: '共享文档已替换你打开的文档。你在加入之前所做的更改不在其中。',
};

const ja: CollabStrings = {
	[tooLarge]:
		'共有セッションからの変更が大きすぎてここでは適用できないため、共有を停止しました。お使いのコピーは変更されていません。',
	[malformed]:
		'共有セッションからの変更を読み取れなかったため、共有を停止しました。お使いのコピーは変更されていません。',
	[rejected]:
		'サーバーが最新の変更を拒否したため、共有を停止しました。お使いのコピーにはその変更が残っています。',
	[full]:
		'共有ドキュメントがサーバーのサイズ上限に達したため、共有を停止しました。お使いのコピーには最新の変更が残っています。',
	[LEFT_OUT_MESSAGE]:
		'共同編集者が送信したコンテンツは、安全でないリンクやファイルの種類など、ここでは許可されていないため除外されました。',
	[DRAWINGS_AS_TEXT_MESSAGE]:
		'他のユーザーが追加した一部の図形描画を保存できませんでした。保存したファイルには、代わりにそのテキストが含まれています。',
	[DRAWINGS_NOT_HERE_MESSAGE]:
		'保存したファイルには次の図形描画が含まれていません: {names}。ドキュメントを共有する前に貼り付けられたものなので、貼り付けたユーザーが保存する必要があります。',
	[LIST_NOT_SHARED_MESSAGE]:
		'作成したリストを共有できません。このドキュメントのリストが多すぎるか、リストが大きすぎます。他のユーザーには、行頭文字や番号のない項目として表示されます。',
	[LIST_NOT_RECEIVED_MESSAGE]:
		'一部の段落は、共有できなかったリストに含まれています。ここでも、保存するファイルでも、行頭文字や番号は付きません。',
	[CHANGES_REPLACED_MESSAGE]:
		'開いていたドキュメントは、共有ドキュメントに置き換えられました。参加する前に行った変更は含まれていません。',
};

const ko: CollabStrings = {
	[tooLarge]:
		'공유 세션의 변경 내용이 너무 커서 여기에 적용할 수 없으므로 공유가 중지되었습니다. 사용자의 복사본은 변경되지 않았습니다.',
	[malformed]:
		'공유 세션의 변경 내용을 읽을 수 없으므로 공유가 중지되었습니다. 사용자의 복사본은 변경되지 않았습니다.',
	[rejected]:
		'서버가 최근 변경 내용을 거부했으므로 공유가 중지되었습니다. 사용자의 복사본에는 변경 내용이 남아 있습니다.',
	[full]:
		'공유 문서가 서버의 크기 제한에 도달했으므로 공유가 중지되었습니다. 사용자의 복사본에는 최근 변경 내용이 남아 있습니다.',
	[LEFT_OUT_MESSAGE]:
		'공동 작업자가 보낸 콘텐츠는 안전하지 않은 링크나 파일 형식처럼 여기에서 허용되지 않아 제외되었습니다.',
	[DRAWINGS_AS_TEXT_MESSAGE]:
		'다른 사용자가 추가한 일부 그리기를 저장할 수 없습니다. 저장된 파일에는 대신 해당 텍스트가 들어 있습니다.',
	[DRAWINGS_NOT_HERE_MESSAGE]:
		'저장된 파일에 다음 그리기가 없습니다: {names}. 문서를 공유하기 전에 붙여 넣은 것이므로 붙여 넣은 사용자가 문서를 저장해야 합니다.',
	[LIST_NOT_SHARED_MESSAGE]:
		'만든 목록을 공유할 수 없습니다. 이 문서에 목록이 너무 많거나 목록이 너무 큽니다. 다른 사용자에게는 글머리 기호나 번호 없이 항목이 표시됩니다.',
	[LIST_NOT_RECEIVED_MESSAGE]:
		'일부 단락이 공유할 수 없는 목록에 있습니다. 여기와 저장하는 파일에서 글머리 기호나 번호가 없습니다.',
	[CHANGES_REPLACED_MESSAGE]:
		'열려 있던 문서가 공유 문서로 바뀌었습니다. 참가하기 전에 변경한 내용은 들어 있지 않습니다.',
};

/** The shared collaboration strings of each display locale. */
export const collabStrings = {
	en,
	fr,
	de,
	es,
	'zh-CN': zh,
	ja,
	ko,
} as const satisfies Record<string, CollabStrings>;

const COLLAB_LOCALES = Object.keys(collabStrings) as (keyof typeof collabStrings)[];

/**
 * `text` in `locale` when it is one of these strings, else `text`. Any BCP 47 tag resolves the
 * way the product UIs resolve theirs (`normalizeLocale`): `zh`, `zh-Hans` and `zh_CN` read
 * Simplified Chinese, `de-AT` reads German, and `zh-TW` or an unsupported tag reads English.
 */
export function translateCollabText(text: string, locale: string | undefined): string {
	const table: CollabStrings = collabStrings[normalizeLocale(locale, COLLAB_LOCALES, 'en')];
	return table[text] ?? text;
}
