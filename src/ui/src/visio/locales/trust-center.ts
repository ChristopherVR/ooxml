import type { VisioLocale } from '../ribbon-locale';

/**
 * The File > Options > Trust Center wording, keyed by the English text like the ribbon's
 * dictionaries (merged into them by `ribbon-locale.ts`). PowerPoint's Trust Center wording, with
 * Visio named in the font download note.
 */
export const VISIO_TRUST_STRINGS: Readonly<Record<VisioLocale, Readonly<Record<string, string>>>> =
	{
		en: {
			'Trust Center': 'Trust Center',
			'Help keep your documents safe and secure.': 'Help keep your documents safe and secure.',
			'Security settings': 'Security settings',
			'These settings help keep the content you open safe. We recommend the defaults.':
				'These settings help keep the content you open safe. We recommend the defaults.',
			'Download fonts that are not installed or embedded (Google Fonts)':
				'Download fonts that are not installed or embedded (Google Fonts)',
			'When on, your browser contacts fonts.googleapis.com and fonts.gstatic.com (or the font server your organisation set up) to get missing fonts. When off, text uses installed, embedded or substitute fonts, so line breaks can differ from Visio.':
				'When on, your browser contacts fonts.googleapis.com and fonts.gstatic.com (or the font server your organisation set up) to get missing fonts. When off, text uses installed, embedded or substitute fonts, so line breaks can differ from Visio.',
			'This setting is managed by your organization':
				'This setting is managed by your organization',
		},
		de: {
			'Trust Center': 'Trust Center',
			'Help keep your documents safe and secure.': 'Sorgen Sie für die Sicherheit Ihrer Dokumente.',
			'Security settings': 'Sicherheitseinstellungen',
			'These settings help keep the content you open safe. We recommend the defaults.':
				'Diese Einstellungen tragen dazu bei, geöffnete Inhalte sicher zu halten. Wir empfehlen die Standardwerte.',
			'Download fonts that are not installed or embedded (Google Fonts)':
				'Nicht installierte oder eingebettete Schriftarten herunterladen (Google Fonts)',
			'When on, your browser contacts fonts.googleapis.com and fonts.gstatic.com (or the font server your organisation set up) to get missing fonts. When off, text uses installed, embedded or substitute fonts, so line breaks can differ from Visio.':
				'Wenn aktiviert, ruft Ihr Browser fehlende Schriftarten von fonts.googleapis.com und fonts.gstatic.com (oder vom Schriftartserver Ihrer Organisation) ab. Wenn deaktiviert, verwendet Text installierte, eingebettete oder Ersatzschriftarten, sodass Zeilenumbrüche von Visio abweichen können.',
			'This setting is managed by your organization':
				'Diese Einstellung wird von Ihrer Organisation verwaltet',
		},
		es: {
			'Trust Center': 'Centro de confianza',
			'Help keep your documents safe and secure.':
				'Ayude a mantener sus documentos seguros y protegidos.',
			'Security settings': 'Configuración de seguridad',
			'These settings help keep the content you open safe. We recommend the defaults.':
				'Esta configuración ayuda a mantener seguro el contenido que abre. Recomendamos los valores predeterminados.',
			'Download fonts that are not installed or embedded (Google Fonts)':
				'Descargar fuentes que no están instaladas ni incrustadas (Google Fonts)',
			'When on, your browser contacts fonts.googleapis.com and fonts.gstatic.com (or the font server your organisation set up) to get missing fonts. When off, text uses installed, embedded or substitute fonts, so line breaks can differ from Visio.':
				'Cuando está activado, el navegador se conecta a fonts.googleapis.com y fonts.gstatic.com (o al servidor de fuentes de su organización) para obtener las fuentes que faltan. Cuando está desactivado, el texto usa fuentes instaladas, incrustadas o sustitutas, por lo que los saltos de línea pueden diferir de Visio.',
			'This setting is managed by your organization':
				'Esta configuración la administra su organización',
		},
		fr: {
			'Trust Center': 'Centre de gestion de la confidentialité',
			'Help keep your documents safe and secure.':
				'Assurez la sécurité et la protection de vos documents.',
			'Security settings': 'Paramètres de sécurité',
			'These settings help keep the content you open safe. We recommend the defaults.':
				'Ces paramètres contribuent à la sécurité du contenu que vous ouvrez. Nous recommandons les valeurs par défaut.',
			'Download fonts that are not installed or embedded (Google Fonts)':
				'Télécharger les polices non installées ni incorporées (Google Fonts)',
			'When on, your browser contacts fonts.googleapis.com and fonts.gstatic.com (or the font server your organisation set up) to get missing fonts. When off, text uses installed, embedded or substitute fonts, so line breaks can differ from Visio.':
				"Lorsque cette option est activée, votre navigateur contacte fonts.googleapis.com et fonts.gstatic.com (ou le serveur de polices de votre organisation) pour obtenir les polices manquantes. Lorsqu'elle est désactivée, le texte utilise des polices installées, incorporées ou de substitution, et les sauts de ligne peuvent donc différer de Visio.",
			'This setting is managed by your organization':
				'Ce paramètre est géré par votre organisation',
		},
		'zh-CN': {
			'Trust Center': '信任中心',
			'Help keep your documents safe and secure.': '帮助确保您的文档安全可靠。',
			'Security settings': '安全设置',
			'These settings help keep the content you open safe. We recommend the defaults.':
				'这些设置有助于确保您打开的内容安全。我们建议使用默认值。',
			'Download fonts that are not installed or embedded (Google Fonts)':
				'下载未安装或未嵌入的字体（Google Fonts）',
			'When on, your browser contacts fonts.googleapis.com and fonts.gstatic.com (or the font server your organisation set up) to get missing fonts. When off, text uses installed, embedded or substitute fonts, so line breaks can differ from Visio.':
				'开启时，浏览器会连接 fonts.googleapis.com 和 fonts.gstatic.com（或贵组织设置的字体服务器）以获取缺少的字体。关闭时，文本使用已安装、已嵌入或替代字体，因此换行可能与 Visio 不同。',
			'This setting is managed by your organization': '此设置由你的组织管理',
		},
		ja: {
			'Trust Center': 'トラスト センター',
			'Help keep your documents safe and secure.':
				'ドキュメントの安全性とセキュリティを保護します。',
			'Security settings': 'セキュリティ設定',
			'These settings help keep the content you open safe. We recommend the defaults.':
				'これらの設定は、開いたコンテンツの安全性を保つのに役立ちます。既定の設定をお勧めします。',
			'Download fonts that are not installed or embedded (Google Fonts)':
				'インストールも埋め込みもされていないフォントをダウンロードする (Google Fonts)',
			'When on, your browser contacts fonts.googleapis.com and fonts.gstatic.com (or the font server your organisation set up) to get missing fonts. When off, text uses installed, embedded or substitute fonts, so line breaks can differ from Visio.':
				'オンにすると、不足しているフォントを取得するために、ブラウザーは fonts.googleapis.com と fonts.gstatic.com (または組織で設定したフォント サーバー) に接続します。オフにすると、インストール済み、埋め込み、または代替のフォントが使用されるため、改行位置が Visio と異なる場合があります。',
			'This setting is managed by your organization': 'この設定は組織によって管理されています',
		},
		ko: {
			'Trust Center': '보안 센터',
			'Help keep your documents safe and secure.': '문서를 안전하게 보호합니다.',
			'Security settings': '보안 설정',
			'These settings help keep the content you open safe. We recommend the defaults.':
				'이 설정은 여는 콘텐츠를 안전하게 유지하는 데 도움이 됩니다. 기본값을 사용하는 것이 좋습니다.',
			'Download fonts that are not installed or embedded (Google Fonts)':
				'설치되거나 포함되지 않은 글꼴 다운로드(Google Fonts)',
			'When on, your browser contacts fonts.googleapis.com and fonts.gstatic.com (or the font server your organisation set up) to get missing fonts. When off, text uses installed, embedded or substitute fonts, so line breaks can differ from Visio.':
				'켜면 브라우저가 누락된 글꼴을 가져오기 위해 fonts.googleapis.com 및 fonts.gstatic.com(또는 조직에서 설정한 글꼴 서버)에 연결합니다. 끄면 텍스트에 설치된 글꼴, 포함된 글꼴 또는 대체 글꼴을 사용하므로 줄 바꿈이 Visio와 다를 수 있습니다.',
			'This setting is managed by your organization': '이 설정은 조직에서 관리합니다',
		},
	};
