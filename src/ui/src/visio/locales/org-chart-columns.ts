import type { VisioLocale } from '../ribbon-locale';

const INTRO =
	"Choose the column that holds each part of the org chart. Reports To is the manager's name, or their ID when you choose a Unique ID column.";

/**
 * Wording of the org chart import's column dialog, keyed by the English text; it loads with it.
 * Not reviewed by native speakers; the Japanese and
 * Korean terms were checked against Microsoft's published ones, 2026-12-24
 * (docs/shared/japanese-korean-terms.md).
 */
export const ORG_COLUMNS_STRINGS: Readonly<
	Record<Exclude<VisioLocale, 'en'>, Readonly<Record<string, string>>>
> = {
	de: {
		'Choose the Columns': 'Spalten auswählen',
		[INTRO]:
			'Wählen Sie die Spalte für jeden Teil des Organigramms. „Berichtet an“ ist der Name des Vorgesetzten oder dessen ID, wenn Sie eine Spalte mit eindeutiger ID wählen.',
		Name: 'Name',
		'Reports To': 'Berichtet an',
		'Title (optional)': 'Titel (optional)',
		'Unique ID (optional)': 'Eindeutige ID (optional)',
		'Department (optional)': 'Abteilung (optional)',
		'Telephone (optional)': 'Telefon (optional)',
		'E-Mail (optional)': 'E-Mail (optional)',
		'(choose a column)': '(Spalte auswählen)',
		'(not used)': '(nicht verwendet)',
		OK: 'OK',
		Cancel: 'Abbrechen',
		'Choose the column with the names.': 'Wählen Sie die Spalte mit den Namen.',
		'Choose the column that says who each person reports to.':
			'Wählen Sie die Spalte, die angibt, an wen jede Person berichtet.',
		'Name and Reports To need different columns.':
			'„Name“ und „Berichtet an“ benötigen verschiedene Spalten.',
		'The sheet has no people.': 'Das Blatt enthält keine Personen.',
	},
	es: {
		'Choose the Columns': 'Elegir las columnas',
		[INTRO]:
			'Elija la columna que contiene cada parte del organigrama. Depende de es el nombre del jefe, o su id. si elige una columna de id. único.',
		Name: 'Nombre',
		'Reports To': 'Depende de',
		'Title (optional)': 'Cargo (opcional)',
		'Unique ID (optional)': 'Id. único (opcional)',
		'Department (optional)': 'Departamento (opcional)',
		'Telephone (optional)': 'Teléfono (opcional)',
		'E-Mail (optional)': 'Correo electrónico (opcional)',
		'(choose a column)': '(elija una columna)',
		'(not used)': '(sin usar)',
		OK: 'Aceptar',
		Cancel: 'Cancelar',
		'Choose the column with the names.': 'Elija la columna con los nombres.',
		'Choose the column that says who each person reports to.':
			'Elija la columna que indica de quién depende cada persona.',
		'Name and Reports To need different columns.':
			'Nombre y Depende de necesitan columnas distintas.',
		'The sheet has no people.': 'La hoja no contiene personas.',
	},
	fr: {
		'Choose the Columns': 'Choisir les colonnes',
		[INTRO]:
			"Choisissez la colonne qui contient chaque élément de l'organigramme. « Dépend de » est le nom du responsable, ou son identifiant si vous choisissez une colonne d'identifiant unique.",
		Name: 'Nom',
		'Reports To': 'Dépend de',
		'Title (optional)': 'Fonction (facultatif)',
		'Unique ID (optional)': 'Identifiant unique (facultatif)',
		'Department (optional)': 'Service (facultatif)',
		'Telephone (optional)': 'Téléphone (facultatif)',
		'E-Mail (optional)': 'E-mail (facultatif)',
		'(choose a column)': '(choisir une colonne)',
		'(not used)': '(non utilisé)',
		OK: 'OK',
		Cancel: 'Annuler',
		'Choose the column with the names.': 'Choisissez la colonne qui contient les noms.',
		'Choose the column that says who each person reports to.':
			'Choisissez la colonne qui indique de qui dépend chaque personne.',
		'Name and Reports To need different columns.':
			'« Nom » et « Dépend de » doivent utiliser des colonnes différentes.',
		'The sheet has no people.': 'La feuille ne contient aucune personne.',
	},
	'zh-CN': {
		'Choose the Columns': '选择列',
		[INTRO]:
			'请选择包含组织结构图各部分的列。“隶属于”是经理的姓名；如果选择了唯一标识列，也可以是经理的标识。',
		Name: '姓名',
		'Reports To': '隶属于',
		'Title (optional)': '职务(可选)',
		'Unique ID (optional)': '唯一标识(可选)',
		'Department (optional)': '部门(可选)',
		'Telephone (optional)': '电话(可选)',
		'E-Mail (optional)': '电子邮件(可选)',
		'(choose a column)': '(选择列)',
		'(not used)': '(不使用)',
		OK: '确定',
		Cancel: '取消',
		'Choose the column with the names.': '请选择包含姓名的列。',
		'Choose the column that says who each person reports to.': '请选择说明每个人隶属于谁的列。',
		'Name and Reports To need different columns.': '“姓名”和“隶属于”需要使用不同的列。',
		'The sheet has no people.': '该工作表中没有人员。',
	},
	ja: {
		'Choose the Columns': '列の選択',
		[INTRO]:
			'組織図の各項目が入力されている列を選んでください。[上司] は上司の名前です。一意の ID の列を選んだ場合は上司の ID も使えます。',
		Name: '名前',
		'Reports To': '上司',
		'Title (optional)': '役職 (省略可)',
		'Unique ID (optional)': '一意の ID (省略可)',
		'Department (optional)': '部署 (省略可)',
		'Telephone (optional)': '電話番号 (省略可)',
		'E-Mail (optional)': '電子メール (省略可)',
		'(choose a column)': '(列を選択)',
		'(not used)': '(使用しない)',
		OK: 'OK',
		Cancel: 'キャンセル',
		'Choose the column with the names.': '名前の列を選んでください。',
		'Choose the column that says who each person reports to.':
			'各人の上司が入力されている列を選んでください。',
		'Name and Reports To need different columns.': '[名前] と [上司] には別の列を選んでください。',
		'The sheet has no people.': 'シートに人が登録されていません。',
	},
	ko: {
		'Choose the Columns': '열 선택',
		[INTRO]:
			'조직도의 각 항목이 들어 있는 열을 선택하세요. 상위 관리자는 관리자의 이름이며, 고유 ID 열을 선택하면 관리자의 ID도 사용할 수 있습니다.',
		Name: '이름',
		'Reports To': '상위 관리자',
		'Title (optional)': '직함(선택 사항)',
		'Unique ID (optional)': '고유 ID(선택 사항)',
		'Department (optional)': '부서(선택 사항)',
		'Telephone (optional)': '전화(선택 사항)',
		'E-Mail (optional)': '전자 메일(선택 사항)',
		'(choose a column)': '(열 선택)',
		'(not used)': '(사용 안 함)',
		OK: '확인',
		Cancel: '취소',
		'Choose the column with the names.': '이름이 있는 열을 선택하세요.',
		'Choose the column that says who each person reports to.':
			'각 사람의 상위 관리자가 있는 열을 선택하세요.',
		'Name and Reports To need different columns.':
			'이름과 상위 관리자에는 서로 다른 열을 선택해야 합니다.',
		'The sheet has no people.': '시트에 사람이 없습니다.',
	},
};

export const orgColumnsText =
	(locale: VisioLocale) =>
	(text: string): string =>
		locale === 'en' ? text : (ORG_COLUMNS_STRINGS[locale][text] ?? text);
