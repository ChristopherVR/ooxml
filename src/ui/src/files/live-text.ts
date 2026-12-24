import { normalizeOfficeLocale, type OfficeLocale } from 'ooxml-core/i18n';
import type { LiveStatus } from './live-document';

/**
 * What the AutoSave switch and the status of live changes say. `{provider}` is the storage's name.
 * It loads with the live changes, so all languages are in one small table.
 */
interface LiveStrings {
	autosave: string;
	on: string;
	off: string;
	/** ScreenTip of the switch. */
	hint: string;
	/** Short states, for the place that otherwise says "Saved". */
	live: string;
	pending: string;
	receiving: string;
	saving: string;
	locked: string;
	conflict: string;
	offline: string;
	/** Under the ribbon, where a state needs more words. */
	lockedNotice: string;
	conflictNotice: string;
	/** For screen readers, after a version was shown. */
	updated: string;
}

const STRINGS: Record<OfficeLocale, LiveStrings> = {
	en: {
		autosave: 'AutoSave',
		on: 'On',
		off: 'Off',
		hint: 'Save your changes to {provider} as you work and show changes by others',
		live: 'Saved to {provider}',
		pending: 'Unsaved changes',
		receiving: 'Getting changes...',
		saving: 'Saving...',
		locked: 'Waiting to save',
		conflict: 'Conflicting changes',
		offline: 'Not up to date, trying again',
		lockedNotice:
			'The file is in use in another app, so {provider} does not accept changes now. Your changes are kept here and saved as soon as possible.',
		conflictNotice:
			'You and someone else changed the same place. Save to choose which version to keep.',
		updated: 'The document was updated with changes by others.',
	},
	fr: {
		autosave: 'Enregistrement automatique',
		on: 'Activé',
		off: 'Désactivé',
		hint: 'Enregistrer vos modifications dans {provider} pendant que vous travaillez et afficher celles des autres',
		live: 'Enregistré dans {provider}',
		pending: 'Modifications non enregistrées',
		receiving: 'Récupération des modifications...',
		saving: 'Enregistrement...',
		locked: 'Enregistrement en attente',
		conflict: 'Modifications en conflit',
		offline: 'Pas à jour, nouvelle tentative',
		lockedNotice:
			"Le fichier est utilisé dans une autre application : {provider} n'accepte pas de modifications pour le moment. Les vôtres sont conservées ici et seront enregistrées dès que possible.",
		conflictNotice:
			'Vous et une autre personne avez modifié le même endroit. Enregistrez pour choisir la version à conserver.',
		updated: "Le document a été mis à jour avec les modifications d'autres personnes.",
	},
	es: {
		autosave: 'Autoguardado',
		on: 'Activado',
		off: 'Desactivado',
		hint: 'Guardar los cambios en {provider} mientras trabaja y mostrar los cambios de otras personas',
		live: 'Guardado en {provider}',
		pending: 'Cambios sin guardar',
		receiving: 'Obteniendo cambios...',
		saving: 'Guardando...',
		locked: 'Esperando para guardar',
		conflict: 'Cambios en conflicto',
		offline: 'Sin actualizar, reintentando',
		lockedNotice:
			'El archivo está en uso en otra aplicación, por lo que {provider} no acepta cambios ahora. Sus cambios se conservan aquí y se guardarán lo antes posible.',
		conflictNotice:
			'Usted y otra persona cambiaron el mismo lugar. Guarde para elegir qué versión conservar.',
		updated: 'El documento se actualizó con cambios de otras personas.',
	},
	de: {
		autosave: 'Automatisches Speichern',
		on: 'Ein',
		off: 'Aus',
		hint: 'Änderungen während der Arbeit in {provider} speichern und Änderungen anderer anzeigen',
		live: 'In {provider} gespeichert',
		pending: 'Nicht gespeicherte Änderungen',
		receiving: 'Änderungen werden abgerufen...',
		saving: 'Wird gespeichert...',
		locked: 'Warten auf Speichern',
		conflict: 'Änderungen in Konflikt',
		offline: 'Nicht aktuell, neuer Versuch folgt',
		lockedNotice:
			'Die Datei wird in einer anderen App verwendet, daher nimmt {provider} gerade keine Änderungen an. Ihre Änderungen bleiben hier erhalten und werden so bald wie möglich gespeichert.',
		conflictNotice:
			'Sie und eine andere Person haben dieselbe Stelle geändert. Speichern Sie, um die gewünschte Version auszuwählen.',
		updated: 'Das Dokument wurde mit Änderungen anderer aktualisiert.',
	},
	'zh-CN': {
		autosave: '自动保存',
		on: '开',
		off: '关',
		hint: '在您工作时将更改保存到 {provider}，并显示其他人的更改',
		live: '已保存到 {provider}',
		pending: '有未保存的更改',
		receiving: '正在获取更改...',
		saving: '正在保存...',
		locked: '等待保存',
		conflict: '更改有冲突',
		offline: '不是最新版本，正在重试',
		lockedNotice:
			'该文件正在其他应用中使用，{provider} 目前不接受更改。您的更改保留在此处，并会尽快保存。',
		conflictNotice: '您和其他人更改了同一位置。请保存以选择要保留的版本。',
		updated: '文档已更新，包含其他人的更改。',
	},
	ja: {
		autosave: '自動保存',
		on: 'オン',
		off: 'オフ',
		hint: '作業中に変更を {provider} に保存し、他のユーザーの変更を表示します',
		live: '{provider} に保存済み',
		pending: '未保存の変更',
		receiving: '変更を取得しています...',
		saving: '保存しています...',
		locked: '保存待ち',
		conflict: '変更の競合',
		offline: '最新ではありません。再試行しています',
		lockedNotice:
			'ファイルは別のアプリで使用中のため、{provider} は現在変更を受け付けません。変更内容はここに保持され、できるだけ早く保存されます。',
		conflictNotice:
			'自分と他のユーザーが同じ場所を変更しました。保存して、残すバージョンを選択してください。',
		updated: '他のユーザーの変更でドキュメントが更新されました。',
	},
	ko: {
		autosave: '자동 저장',
		on: '켜기',
		off: '끄기',
		hint: '작업하는 동안 변경 내용을 {provider}에 저장하고 다른 사용자의 변경 내용을 표시합니다',
		live: '{provider}에 저장됨',
		pending: '저장되지 않은 변경 내용',
		receiving: '변경 내용을 가져오는 중...',
		saving: '저장하는 중...',
		locked: '저장 대기 중',
		conflict: '변경 내용 충돌',
		offline: '최신 상태가 아님, 다시 시도하는 중',
		lockedNotice:
			'파일이 다른 앱에서 사용 중이므로 {provider}에서 지금은 변경 내용을 받지 않습니다. 변경 내용은 여기에 보관되며 가능한 한 빨리 저장됩니다.',
		conflictNotice:
			'나와 다른 사용자가 같은 위치를 변경했습니다. 저장하여 유지할 버전을 선택하세요.',
		updated: '다른 사용자의 변경 내용으로 문서가 업데이트되었습니다.',
	},
};

export interface LiveText {
	readonly lang: OfficeLocale;
	t(key: keyof LiveStrings): string;
	/** The short text for a status. */
	state(status: LiveStatus): string;
	/** The longer text for a state that needs one. */
	notice(status: LiveStatus): string | undefined;
}

export function liveText(locale: string | undefined, provider = 'OneDrive'): LiveText {
	const lang = normalizeOfficeLocale(locale);
	const t = (key: keyof LiveStrings) => STRINGS[lang][key].replaceAll('{provider}', () => provider);
	return {
		lang,
		t,
		state: ({ state }) => t(state),
		notice: ({ state }) =>
			state === 'locked'
				? t('lockedNotice')
				: state === 'conflict'
					? t('conflictNotice')
					: undefined,
	};
}
