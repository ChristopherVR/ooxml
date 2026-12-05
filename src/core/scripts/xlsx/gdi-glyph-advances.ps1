# Measures the advance widths Windows lays text out with at whole pixel ems (Windows, manual):
# GetTextExtentPoint32 of each character in a GDI font of `-ppem` height, the documented
# text-extent API whose output Excel's row AutoFit follows on screen and its PDF export on the
# printer (issue #752), and GetTextMetrics' ascent, which sets the slant Excel allows italic
# text. Hinting makes these whole-pixel widths differ from the rounded design advances for a few
# characters at each pixel em; feed the output to make-hinted-advances.py.
#
#   pwsh src/core/scripts/xlsx/gdi-glyph-advances.ps1 -Out advances.tsv
#
# The ems are the screen's (8 to 48 px, 6 to 36 pt at 96 dpi), the 600 dpi printer's for every
# half point from 6 to 36 pt, and 2048 (the fonts' units per em, where nothing is rounded). Fonts
# Office downloads on demand (Aptos) are not installed for GDI: pass their folders with
# -FontFolders, separated by semicolons (Office keeps them under %LOCALAPPDATA%\Microsoft\FontCache\4\CloudFonts), and they
# are added for this process only (AddFontResourceEx, FR_PRIVATE).
param(
	[Parameter(Mandatory = $true)][string]$Out,
	[string[]]$Families = @(
		'Calibri', 'Calibri Light', 'Aptos', 'Aptos Display', 'Aptos Narrow', 'Arial',
		'Times New Roman', 'Cambria', 'Segoe UI', 'Courier New', 'Consolas', 'Verdana', 'Tahoma',
		'Georgia'
	),
	[string]$FontFolders = ''
)

Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
public static class GdiAdvances {
	[DllImport("gdi32.dll", CharSet = CharSet.Unicode)]
	public static extern int AddFontResourceExW(string path, uint flags, IntPtr reserved);
	[DllImport("gdi32.dll", CharSet = CharSet.Unicode)]
	static extern IntPtr CreateFontW(int h, int w, int e, int o, int weight, uint italic, uint underline,
		uint strike, uint charset, uint outPrecision, uint clipPrecision, uint quality, uint pitch, string face);
	[DllImport("gdi32.dll")] static extern IntPtr CreateCompatibleDC(IntPtr dc);
	[DllImport("gdi32.dll")] static extern bool DeleteDC(IntPtr dc);
	[DllImport("gdi32.dll")] static extern IntPtr SelectObject(IntPtr dc, IntPtr o);
	[DllImport("gdi32.dll")] static extern bool DeleteObject(IntPtr o);
	[DllImport("gdi32.dll", CharSet = CharSet.Unicode)]
	static extern int GetTextFaceW(IntPtr dc, int count, System.Text.StringBuilder face);
	[StructLayout(LayoutKind.Sequential)] struct Size { public int cx; public int cy; }
	[DllImport("gdi32.dll", CharSet = CharSet.Unicode)]
	static extern bool GetTextExtentPoint32W(IntPtr dc, string s, int n, out Size size);
	[StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
	struct TextMetric {
		public int Height, Ascent, Descent, InternalLeading, ExternalLeading, AveCharWidth, MaxCharWidth,
			Weight, Overhang, DigitizedAspectX, DigitizedAspectY;
		public char FirstChar, LastChar, DefaultChar, BreakChar;
		public byte Italic, Underlined, StruckOut, PitchAndFamily, FontCharSet;
	}
	[DllImport("gdi32.dll", CharSet = CharSet.Unicode)]
	static extern bool GetTextMetricsW(IntPtr dc, out TextMetric metric);
	// The face GDI picked, the ascent, then the width of each of `codes`, tab separated.
	public static string Measure(string face, int ppem, int weight, bool italic, int[] codes) {
		IntPtr dc = CreateCompatibleDC(IntPtr.Zero);
		IntPtr font = CreateFontW(-ppem, 0, 0, 0, weight, italic ? 1u : 0u, 0, 0, 1, 0, 0, 0, 0, face);
		IntPtr old = SelectObject(dc, font);
		var picked = new System.Text.StringBuilder(64);
		GetTextFaceW(dc, 64, picked);
		TextMetric metric;
		GetTextMetricsW(dc, out metric);
		var widths = new string[codes.Length];
		for (int i = 0; i < codes.Length; i++) {
			Size size;
			GetTextExtentPoint32W(dc, ((char)codes[i]).ToString(), 1, out size);
			widths[i] = size.cx.ToString();
		}
		SelectObject(dc, old);
		DeleteObject(font);
		DeleteDC(dc);
		return picked + "\t" + metric.Ascent + "\t" + string.Join(" ", widths);
	}
}
"@

foreach ($folder in $FontFolders.Split(';', [StringSplitOptions]::RemoveEmptyEntries)) {
	foreach ($file in Get-ChildItem -Path $folder -File -Recurse | Where-Object Extension -in '.ttf', '.otf') {
		[void][GdiAdvances]::AddFontResourceExW($file.FullName, 0x10, [IntPtr]::Zero)
	}
}

# Printable ASCII, then Latin-1 Supplement and Latin Extended-A (for the accented letters).
$codes = @(32..126) + @(160..383)
$printEms = @(12..72 | ForEach-Object { [Math]::Floor($_ / 2 * 600 / 72 + 0.5) } | Sort-Object -Unique)
$ems = @(8..48) + $printEms + @(2048)
$lines = New-Object System.Collections.Generic.List[string]
$lines.Add("family`tface`tppem`tpicked`tascent`tcode points $($codes -join ' ')")
foreach ($family in $Families) {
	foreach ($face in @(@('regular', 400, $false), @('bold', 700, $false), @('italic', 400, $true), @('bolditalic', 700, $true))) {
		foreach ($ppem in $ems) {
			$row = [GdiAdvances]::Measure($family, $ppem, $face[1], $face[2], $codes)
			$lines.Add("$family`t$($face[0])`t$ppem`t$row")
		}
	}
}
$lines | Set-Content -Path $Out -Encoding utf8
