import type { VisioLocale } from '../ribbon-locale';

/**
 * Wording of the Issues window and Check Diagram, keyed by the English text. Loaded for another
 * language when the window is first open. Not reviewed by native speakers.
 */
const en = {
	Issues: 'Issues',
	'Close the Issues window': 'Close the Issues window',
	'Diagram issues': 'Diagram issues',
	'Show ignored issues': 'Show ignored issues',
	"Generic checks first, then the drawing's own rules. What you ignore of the drawing's own rules is saved in an editable drawing; anything else is remembered until it is closed.":
		"Generic checks first, then the drawing's own rules. What you ignore of the drawing's own rules is saved in an editable drawing; anything else is remembered until it is closed.",
	Document: 'Document',
	'Saved earlier, not checked now': 'Saved earlier, not checked now',
	Ignored: 'Ignored',
	'Run Check Diagram to find issues.': 'Run Check Diagram to find issues.',
	"Checking the drawing's own rules…": "Checking the drawing's own rules…",
	'1 issue.': '1 issue.',
	'{count} issues.': '{count} issues.',
	'1 issue, {ignored} ignored.': '1 issue, {ignored} ignored.',
	'{count} issues, {ignored} ignored.': '{count} issues, {ignored} ignored.',
	'Check Diagram found no issues.': 'Check Diagram found no issues.',
	'Check Diagram found 1 issue.': 'Check Diagram found 1 issue.',
	'Check Diagram found {count} issues.': 'Check Diagram found {count} issues.',
	'1 rule was not checked.': '1 rule was not checked.',
	'{count} rules were not checked.': '{count} rules were not checked.',
	'An add-in checks this rule with its own code.': 'An add-in checks this rule with its own code.',
	'The rules need more work than one check does.': 'The rules need more work than one check does.',
	'It uses something this viewer cannot work out.':
		'It uses something this viewer cannot work out.',
	'It uses something this viewer cannot work out: {detail}':
		'It uses something this viewer cannot work out: {detail}',
	'The check failed: {reason}': 'The check failed: {reason}',
	'And {count} more.': 'And {count} more.',
	'The drawing changed during the check. Run Check Diagram again.':
		'The drawing changed during the check. Run Check Diagram again.',
	"The drawing's own rules were not checked: {reason}":
		"The drawing's own rules were not checked: {reason}",
	'Ignored: {issue}': 'Ignored: {issue}',
	'No longer ignored: {issue}': 'No longer ignored: {issue}',
	'Ignored the rule: {rule}': 'Ignored the rule: {rule}',
	'The rule is used again: {rule}': 'The rule is used again: {rule}',
	'Stop Ignoring Issue': 'Stop Ignoring Issue',
	'Ignore Rule': 'Ignore Rule',
	'Stop Ignoring Rule': 'Stop Ignoring Rule',
	'Ignore This Issue: select an issue in the Issues window first.':
		'Ignore This Issue: select an issue in the Issues window first.',
	'Ignore This Issue (saved in the drawing)': 'Ignore This Issue (saved in the drawing)',
	'Ignore This Issue (for this session; not saved in the file)':
		'Ignore This Issue (for this session; not saved in the file)',
	'Check Diagram uses {name}.': 'Check Diagram uses {name}.',
	'Check Diagram no longer uses {name}.': 'Check Diagram no longer uses {name}.',
	'Open the drawing for editing to change its rule sets.':
		'Open the drawing for editing to change its rule sets.',
	'{file} is too large to open.': '{file} is too large to open.',
	'{file} could not be read.': '{file} could not be read.',
	'Imported the rule sets of {file}.': 'Imported the rule sets of {file}.',
	'Import Rules From: copy the rule sets of another drawing':
		'Import Rules From: copy the rule sets of another drawing',
};
type Strings = Record<keyof typeof en, string>;

const de: Strings = {
	Issues: 'Probleme',
	'Close the Issues window': 'Fenster „Probleme“ schließen',
	'Diagram issues': 'Probleme im Diagramm',
	'Show ignored issues': 'Ignorierte Probleme anzeigen',
	"Generic checks first, then the drawing's own rules. What you ignore of the drawing's own rules is saved in an editable drawing; anything else is remembered until it is closed.":
		'Zuerst allgemeine Prüfungen, dann die eigenen Regeln der Zeichnung. Was Sie von den eigenen Regeln ignorieren, wird in einer bearbeitbaren Zeichnung gespeichert; alles andere gilt, bis sie geschlossen wird.',
	Document: 'Dokument',
	'Saved earlier, not checked now': 'Früher gespeichert, jetzt nicht geprüft',
	Ignored: 'Ignoriert',
	'Run Check Diagram to find issues.':
		'Führen Sie „Diagramm überprüfen“ aus, um Probleme zu finden.',
	"Checking the drawing's own rules…": 'Die eigenen Regeln der Zeichnung werden geprüft…',
	'1 issue.': '1 Problem.',
	'{count} issues.': '{count} Probleme.',
	'1 issue, {ignored} ignored.': '1 Problem, {ignored} ignoriert.',
	'{count} issues, {ignored} ignored.': '{count} Probleme, {ignored} ignoriert.',
	'Check Diagram found no issues.': 'Die Überprüfung hat keine Probleme gefunden.',
	'Check Diagram found 1 issue.': 'Die Überprüfung hat 1 Problem gefunden.',
	'Check Diagram found {count} issues.': 'Die Überprüfung hat {count} Probleme gefunden.',
	'1 rule was not checked.': '1 Regel wurde nicht geprüft.',
	'{count} rules were not checked.': '{count} Regeln wurden nicht geprüft.',
	'An add-in checks this rule with its own code.': 'Ein Add-In prüft diese Regel mit eigenem Code.',
	'The rules need more work than one check does.':
		'Die Regeln brauchen mehr Rechenarbeit, als eine Prüfung leistet.',
	'It uses something this viewer cannot work out.':
		'Sie verwendet etwas, das dieser Viewer nicht berechnen kann.',
	'It uses something this viewer cannot work out: {detail}':
		'Sie verwendet etwas, das dieser Viewer nicht berechnen kann: {detail}',
	'The check failed: {reason}': 'Die Prüfung ist fehlgeschlagen: {reason}',
	'And {count} more.': 'Und {count} weitere.',
	'The drawing changed during the check. Run Check Diagram again.':
		'Die Zeichnung wurde während der Prüfung geändert. Führen Sie „Diagramm überprüfen“ erneut aus.',
	"The drawing's own rules were not checked: {reason}":
		'Die eigenen Regeln der Zeichnung wurden nicht geprüft: {reason}',
	'Ignored: {issue}': 'Ignoriert: {issue}',
	'No longer ignored: {issue}': 'Nicht mehr ignoriert: {issue}',
	'Ignored the rule: {rule}': 'Regel ignoriert: {rule}',
	'The rule is used again: {rule}': 'Regel wird wieder verwendet: {rule}',
	'Stop Ignoring Issue': 'Problem nicht mehr ignorieren',
	'Ignore Rule': 'Regel ignorieren',
	'Stop Ignoring Rule': 'Regel nicht mehr ignorieren',
	'Ignore This Issue: select an issue in the Issues window first.':
		'Dieses Problem ignorieren: Wählen Sie zuerst ein Problem im Fenster „Probleme“ aus.',
	'Ignore This Issue (saved in the drawing)':
		'Dieses Problem ignorieren (wird in der Zeichnung gespeichert)',
	'Ignore This Issue (for this session; not saved in the file)':
		'Dieses Problem ignorieren (für diese Sitzung; wird nicht in der Datei gespeichert)',
	'Check Diagram uses {name}.': '„Diagramm überprüfen“ verwendet {name}.',
	'Check Diagram no longer uses {name}.': '„Diagramm überprüfen“ verwendet {name} nicht mehr.',
	'Open the drawing for editing to change its rule sets.':
		'Öffnen Sie die Zeichnung zum Bearbeiten, um ihre Regelsätze zu ändern.',
	'{file} is too large to open.': '{file} ist zu groß zum Öffnen.',
	'{file} could not be read.': '{file} konnte nicht gelesen werden.',
	'Imported the rule sets of {file}.': 'Die Regelsätze von {file} wurden importiert.',
	'Import Rules From: copy the rule sets of another drawing':
		'Regeln importieren aus: Regelsätze einer anderen Zeichnung kopieren',
};

const es: Strings = {
	Issues: 'Problemas',
	'Close the Issues window': 'Cerrar la ventana Problemas',
	'Diagram issues': 'Problemas del diagrama',
	'Show ignored issues': 'Mostrar los problemas omitidos',
	"Generic checks first, then the drawing's own rules. What you ignore of the drawing's own rules is saved in an editable drawing; anything else is remembered until it is closed.":
		'Primero las comprobaciones generales y después las reglas propias del dibujo. Lo que omita de las reglas propias se guarda en un dibujo editable; lo demás se recuerda hasta que se cierre.',
	Document: 'Documento',
	'Saved earlier, not checked now': 'Guardado antes, sin comprobar ahora',
	Ignored: 'Omitido',
	'Run Check Diagram to find issues.': 'Ejecute Comprobar diagrama para buscar problemas.',
	"Checking the drawing's own rules…": 'Comprobando las reglas propias del dibujo…',
	'1 issue.': '1 problema.',
	'{count} issues.': '{count} problemas.',
	'1 issue, {ignored} ignored.': '1 problema, {ignored} omitidos.',
	'{count} issues, {ignored} ignored.': '{count} problemas, {ignored} omitidos.',
	'Check Diagram found no issues.': 'La comprobación no encontró problemas.',
	'Check Diagram found 1 issue.': 'La comprobación encontró 1 problema.',
	'Check Diagram found {count} issues.': 'La comprobación encontró {count} problemas.',
	'1 rule was not checked.': 'No se comprobó 1 regla.',
	'{count} rules were not checked.': 'No se comprobaron {count} reglas.',
	'An add-in checks this rule with its own code.':
		'Un complemento comprueba esta regla con su propio código.',
	'The rules need more work than one check does.':
		'Las reglas requieren más trabajo del que hace una comprobación.',
	'It uses something this viewer cannot work out.': 'Usa algo que este visor no puede calcular.',
	'It uses something this viewer cannot work out: {detail}':
		'Usa algo que este visor no puede calcular: {detail}',
	'The check failed: {reason}': 'La comprobación falló: {reason}',
	'And {count} more.': 'Y {count} más.',
	'The drawing changed during the check. Run Check Diagram again.':
		'El dibujo cambió durante la comprobación. Vuelva a ejecutar Comprobar diagrama.',
	"The drawing's own rules were not checked: {reason}":
		'No se comprobaron las reglas propias del dibujo: {reason}',
	'Ignored: {issue}': 'Omitido: {issue}',
	'No longer ignored: {issue}': 'Ya no se omite: {issue}',
	'Ignored the rule: {rule}': 'Regla omitida: {rule}',
	'The rule is used again: {rule}': 'La regla se usa de nuevo: {rule}',
	'Stop Ignoring Issue': 'Dejar de omitir el problema',
	'Ignore Rule': 'Omitir regla',
	'Stop Ignoring Rule': 'Dejar de omitir la regla',
	'Ignore This Issue: select an issue in the Issues window first.':
		'Omitir este problema: seleccione primero un problema en la ventana Problemas.',
	'Ignore This Issue (saved in the drawing)': 'Omitir este problema (se guarda en el dibujo)',
	'Ignore This Issue (for this session; not saved in the file)':
		'Omitir este problema (en esta sesión; no se guarda en el archivo)',
	'Check Diagram uses {name}.': 'Comprobar diagrama usa {name}.',
	'Check Diagram no longer uses {name}.': 'Comprobar diagrama ya no usa {name}.',
	'Open the drawing for editing to change its rule sets.':
		'Abra el dibujo para editarlo y cambiar sus conjuntos de reglas.',
	'{file} is too large to open.': '{file} es demasiado grande para abrirlo.',
	'{file} could not be read.': 'No se pudo leer {file}.',
	'Imported the rule sets of {file}.': 'Se importaron los conjuntos de reglas de {file}.',
	'Import Rules From: copy the rule sets of another drawing':
		'Importar reglas desde: copiar los conjuntos de reglas de otro dibujo',
};

const fr: Strings = {
	Issues: 'Problèmes',
	'Close the Issues window': 'Fermer la fenêtre Problèmes',
	'Diagram issues': 'Problèmes du diagramme',
	'Show ignored issues': 'Afficher les problèmes ignorés',
	"Generic checks first, then the drawing's own rules. What you ignore of the drawing's own rules is saved in an editable drawing; anything else is remembered until it is closed.":
		'D’abord les vérifications générales, puis les règles propres au dessin. Ce que vous ignorez des règles propres est enregistré dans un dessin modifiable ; le reste est mémorisé jusqu’à sa fermeture.',
	Document: 'Document',
	'Saved earlier, not checked now': 'Enregistré auparavant, non vérifié cette fois',
	Ignored: 'Ignoré',
	'Run Check Diagram to find issues.':
		'Exécutez Vérifier le diagramme pour rechercher des problèmes.',
	"Checking the drawing's own rules…": 'Vérification des règles propres au dessin…',
	'1 issue.': '1 problème.',
	'{count} issues.': '{count} problèmes.',
	'1 issue, {ignored} ignored.': '1 problème, {ignored} ignorés.',
	'{count} issues, {ignored} ignored.': '{count} problèmes, {ignored} ignorés.',
	'Check Diagram found no issues.': 'La vérification n’a trouvé aucun problème.',
	'Check Diagram found 1 issue.': 'La vérification a trouvé 1 problème.',
	'Check Diagram found {count} issues.': 'La vérification a trouvé {count} problèmes.',
	'1 rule was not checked.': '1 règle n’a pas été vérifiée.',
	'{count} rules were not checked.': '{count} règles n’ont pas été vérifiées.',
	'An add-in checks this rule with its own code.':
		'Un complément vérifie cette règle avec son propre code.',
	'The rules need more work than one check does.':
		'Les règles demandent plus de travail qu’une vérification n’en fait.',
	'It uses something this viewer cannot work out.':
		'Elle utilise un élément que cette visionneuse ne peut pas calculer.',
	'It uses something this viewer cannot work out: {detail}':
		'Elle utilise un élément que cette visionneuse ne peut pas calculer : {detail}',
	'The check failed: {reason}': 'La vérification a échoué : {reason}',
	'And {count} more.': 'Et {count} de plus.',
	'The drawing changed during the check. Run Check Diagram again.':
		'Le dessin a changé pendant la vérification. Exécutez à nouveau Vérifier le diagramme.',
	"The drawing's own rules were not checked: {reason}":
		'Les règles propres au dessin n’ont pas été vérifiées : {reason}',
	'Ignored: {issue}': 'Ignoré : {issue}',
	'No longer ignored: {issue}': 'N’est plus ignoré : {issue}',
	'Ignored the rule: {rule}': 'Règle ignorée : {rule}',
	'The rule is used again: {rule}': 'La règle est de nouveau utilisée : {rule}',
	'Stop Ignoring Issue': 'Ne plus ignorer le problème',
	'Ignore Rule': 'Ignorer la règle',
	'Stop Ignoring Rule': 'Ne plus ignorer la règle',
	'Ignore This Issue: select an issue in the Issues window first.':
		'Ignorer ce problème : sélectionnez d’abord un problème dans la fenêtre Problèmes.',
	'Ignore This Issue (saved in the drawing)': 'Ignorer ce problème (enregistré dans le dessin)',
	'Ignore This Issue (for this session; not saved in the file)':
		'Ignorer ce problème (pour cette session ; non enregistré dans le fichier)',
	'Check Diagram uses {name}.': 'Vérifier le diagramme utilise {name}.',
	'Check Diagram no longer uses {name}.': 'Vérifier le diagramme n’utilise plus {name}.',
	'Open the drawing for editing to change its rule sets.':
		'Ouvrez le dessin en modification pour changer ses ensembles de règles.',
	'{file} is too large to open.': '{file} est trop volumineux pour être ouvert.',
	'{file} could not be read.': 'Impossible de lire {file}.',
	'Imported the rule sets of {file}.': 'Les ensembles de règles de {file} ont été importés.',
	'Import Rules From: copy the rule sets of another drawing':
		'Importer les règles depuis : copier les ensembles de règles d’un autre dessin',
};

const zhCN: Strings = {
	Issues: '问题',
	'Close the Issues window': '关闭“问题”窗口',
	'Diagram issues': '图表问题',
	'Show ignored issues': '显示已忽略的问题',
	"Generic checks first, then the drawing's own rules. What you ignore of the drawing's own rules is saved in an editable drawing; anything else is remembered until it is closed.":
		'先执行通用检查，再检查绘图自带的规则。对自带规则的忽略会保存在可编辑的绘图中；其他忽略仅保留到绘图关闭。',
	Document: '文档',
	'Saved earlier, not checked now': '先前保存，本次未检查',
	Ignored: '已忽略',
	'Run Check Diagram to find issues.': '运行“检查图表”以查找问题。',
	"Checking the drawing's own rules…": '正在检查绘图自带的规则…',
	'1 issue.': '1 个问题。',
	'{count} issues.': '{count} 个问题。',
	'1 issue, {ignored} ignored.': '1 个问题，已忽略 {ignored} 个。',
	'{count} issues, {ignored} ignored.': '{count} 个问题，已忽略 {ignored} 个。',
	'Check Diagram found no issues.': '检查图表未发现问题。',
	'Check Diagram found 1 issue.': '检查图表发现 1 个问题。',
	'Check Diagram found {count} issues.': '检查图表发现 {count} 个问题。',
	'1 rule was not checked.': '1 条规则未检查。',
	'{count} rules were not checked.': '{count} 条规则未检查。',
	'An add-in checks this rule with its own code.': '此规则由加载项用其自身代码检查。',
	'The rules need more work than one check does.': '这些规则所需的计算量超过一次检查的上限。',
	'It uses something this viewer cannot work out.': '它使用了此查看器无法计算的内容。',
	'It uses something this viewer cannot work out: {detail}':
		'它使用了此查看器无法计算的内容：{detail}',
	'The check failed: {reason}': '检查失败：{reason}',
	'And {count} more.': '还有 {count} 条。',
	'The drawing changed during the check. Run Check Diagram again.':
		'检查期间绘图已更改。请重新运行“检查图表”。',
	"The drawing's own rules were not checked: {reason}": '未检查绘图自带的规则：{reason}',
	'Ignored: {issue}': '已忽略：{issue}',
	'No longer ignored: {issue}': '不再忽略：{issue}',
	'Ignored the rule: {rule}': '已忽略规则：{rule}',
	'The rule is used again: {rule}': '重新使用规则：{rule}',
	'Stop Ignoring Issue': '停止忽略问题',
	'Ignore Rule': '忽略规则',
	'Stop Ignoring Rule': '停止忽略规则',
	'Ignore This Issue: select an issue in the Issues window first.':
		'忽略此问题：请先在“问题”窗口中选择一个问题。',
	'Ignore This Issue (saved in the drawing)': '忽略此问题（保存在绘图中）',
	'Ignore This Issue (for this session; not saved in the file)':
		'忽略此问题（仅限本次会话；不保存在文件中）',
	'Check Diagram uses {name}.': '“检查图表”使用 {name}。',
	'Check Diagram no longer uses {name}.': '“检查图表”不再使用 {name}。',
	'Open the drawing for editing to change its rule sets.': '请打开绘图进行编辑以更改其规则集。',
	'{file} is too large to open.': '{file} 太大，无法打开。',
	'{file} could not be read.': '无法读取 {file}。',
	'Imported the rule sets of {file}.': '已导入 {file} 的规则集。',
	'Import Rules From: copy the rule sets of another drawing': '导入规则自：复制另一绘图的规则集',
};

export const VISIO_ISSUES_STRINGS = { en, de, es, fr, 'zh-CN': zhCN } satisfies Record<
	VisioLocale,
	Strings
>;
