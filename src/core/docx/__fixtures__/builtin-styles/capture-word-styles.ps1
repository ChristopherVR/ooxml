# Captures the style definitions Word 16 writes when a built-in style is first applied.
# Windows, real Word, manual: `pwsh capture-word-styles.ps1 -Out <folder>`, then
# `node generate-builtin-styles.mjs <folder>`. The documents start from a template holding only
# Normal and the default character, table and list styles, so the definitions are Word's own and
# not those of the local Normal.dotm; each style is applied in a new document, which is saved.
param([string]$Out = "$PSScriptRoot\captured")
$names = @(
	'Heading 1', 'Heading 2', 'Heading 3', 'Heading 4', 'Heading 5', 'Heading 6', 'Heading 7',
	'Heading 8', 'Heading 9', 'Title', 'Subtitle', 'Quote', 'Intense Quote', 'List Paragraph',
	'Caption', 'No Spacing', 'TOC Heading', 'TOC 1', 'TOC 2', 'TOC 3', 'TOC 4', 'TOC 5', 'TOC 6',
	'TOC 7', 'TOC 8', 'TOC 9', 'Strong', 'Emphasis', 'Subtle Emphasis', 'Intense Emphasis',
	'Subtle Reference', 'Intense Reference', 'Book Title',
	'Body Text', 'Body Text 2', 'Body Text 3', 'Body Text Indent', 'Body Text Indent 2',
	'Body Text Indent 3', 'Body Text First Indent', 'Body Text First Indent 2',
	'Header', 'Footer', 'Footnote Text', 'Footnote Reference', 'Endnote Text', 'Endnote Reference',
	'Hyperlink', 'FollowedHyperlink',
	'Index 1', 'Index 2', 'Index 3', 'Index 4', 'Index 5', 'Index 6', 'Index 7', 'Index 8', 'Index 9',
	'Index Heading', 'Table of Figures', 'Table of Authorities', 'TOA Heading',
	'Block Text', 'Plain Text', 'Bibliography', 'Balloon Text', 'Comment Text', 'Comment Reference',
	'Document Map', 'Line Number', 'Page Number', 'E-mail Signature', 'Salutation', 'Closing',
	'HTML Acronym', 'HTML Address', 'HTML Cite', 'HTML Code', 'HTML Definition',
	'HTML Keyboard', 'HTML Preformatted', 'HTML Sample', 'HTML Typewriter', 'HTML Variable',
	'List Continue', 'List Continue 2', 'List Continue 3', 'List Continue 4', 'List Continue 5',
	'Macro Text', 'Message Header', 'Note Heading', 'Normal (Web)',
	'Hashtag', 'Mention', 'Unresolved Mention', 'SmartLink', 'Smart Hyperlink',
	'Date', 'Signature', 'Envelope Address', 'Envelope Return',
	'Normal Indent', 'Comment Subject', 'Placeholder Text', 'z-Top of Form', 'z-Bottom of Form'
)
Add-Type -AssemblyName System.IO.Compression
New-Item -ItemType Directory -Force $Out | Out-Null
$word = New-Object -ComObject Word.Application
$word.AutomationSecurity = 3
$word.Visible = $false
$word.DisplayAlerts = 0
function Save-Document($doc, $file) {
	try { $doc.SaveAs2($file, 12) } finally { $doc.Close(0) }
}
try {
	# The template: a blank document with every style but the four defaults removed.
	$template = Join-Path $Out 'base.dotx'
	Save-Document ($word.Documents.Add()) $template.Replace('.dotx', '.docx')
	Move-Item -Force $template.Replace('.dotx', '.docx') $template
	$zip = [System.IO.Compression.ZipFile]::Open($template, 'Update')
	try {
		foreach ($part in @('word/styles.xml', '[Content_Types].xml')) {
			$entry = $zip.GetEntry($part)
			$reader = New-Object System.IO.StreamReader($entry.Open())
			$xml = $reader.ReadToEnd()
			$reader.Close()
			if ($part -eq 'word/styles.xml') {
				$xml = [regex]::Replace($xml, '<w:style [^>]*>[\s\S]*?</w:style>', {
						param($m)
						if ($m.Value -match 'w:styleId="(Normal|DefaultParagraphFont|TableNormal|NoList)"') { $m.Value } else { '' }
					})
			} else { $xml = $xml.Replace('document.main+xml', 'template.main+xml') }
			$entry.Delete()
			$writer = New-Object System.IO.StreamWriter($zip.CreateEntry($part).Open())
			$writer.Write($xml)
			$writer.Close()
		}
	} finally { $zip.Dispose() }
	foreach ($name in @('') + $names) {
		$doc = $word.Documents.Add($template)
		$doc.Content.Text = 'Sample'
		if ($name) { $doc.Paragraphs.Item(1).Range.Style = $name }
		$file = Join-Path $Out (($(if ($name) { $name } else { 'blank' }) -replace ' ', '-') + '.docx')
		Save-Document $doc $file
	}
} finally { if ($word.Documents.Count -eq 0) { $word.Quit() } }
