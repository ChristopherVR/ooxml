// The two HTML bodies of issue #702: a newsletter with a coloured table, and an Outlook-style
// reply (a `<style>` block with Mso classes, a bordered table with a grey header row and
// right-aligned amounts, a grey 9 pt signature, a top-border separator and a quote bar).

export const NEWSLETTER = `<body style="margin:0;background:#eeeeee;font-family:Arial,sans-serif">
<table width="600" align="center" cellpadding="0" cellspacing="0" style="width:600px;background:#ffffff">
<tr><td colspan="3" style="background:#1f4e79;color:#ffffff;font-size:24px;font-weight:bold;padding:16px;text-align:center">Monthly update</td></tr>
<tr><td width="200" style="background:#00bb55;color:#ffffff;padding:12px">LEFT white on green</td>
<td width="200" style="padding:12px;font-size:12px">MIDDLE lorem ipsum dolor sit amet, consectetur adipiscing elit, sed do eiusmod tempor.</td>
<td width="200" style="background:#ffcc00;padding:12px;text-align:right">RIGHT on yellow</td></tr>
<tr><td colspan="3" style="padding:12px;text-align:center"><a href="https://example.com/" style="background:#1f4e79;color:#ffffff;padding:8px 16px;text-decoration:none">Read more</a></td></tr>
<tr><td colspan="3" style="font-size:10px;color:#888888;padding:12px;text-align:center">Footer in small grey text</td></tr>
</table></body>`;

export const OUTLOOK_REPLY = `<html><head><meta http-equiv=Content-Type content="text/html; charset=utf-8">
<style><!--
@font-face {font-family:Calibri; panose-1:2 15 5 2 2 2 4 3 2 4;}
p.MsoNormal, li.MsoNormal, div.MsoNormal {margin:0cm; font-size:11.0pt; font-family:"Calibri",sans-serif;}
a:link, span.MsoHyperlink {mso-style-priority:99; color:#0563C1; text-decoration:underline;}
p.Signature {margin:0cm; font-size:9.0pt; font-family:"Calibri",sans-serif; color:#7F7F7F;}
.amount {text-align:right;}
@media screen and (max-width:600px) { p.MsoNormal {font-size:30pt;} }
@page WordSection1 {size:612.0pt 792.0pt; margin:72.0pt 72.0pt 72.0pt 72.0pt;}
div.WordSection1 {page:WordSection1;}
--></style></head>
<body lang=EN-US link="#0563C1" vlink="#954F72">
<div class=WordSection1>
<p class=MsoNormal>Hi Anna,</p>
<p class=MsoNormal>&nbsp;</p>
<p class=MsoNormal>Here are the figures:</p>
<table class=MsoTableGrid border=1 cellspacing=0 cellpadding=0 style="border-collapse:collapse;border:none">
<tr><td width=200 valign=top style="width:150pt;border:solid #A6A6A6 1.0pt;background:#D9D9D9;padding:0cm 5.4pt 0cm 5.4pt"><p class=MsoNormal><b>Item</b></p></td>
<td width=100 valign=top style="width:75pt;border:solid #A6A6A6 1.0pt;border-left:none;background:#D9D9D9;padding:0cm 5.4pt 0cm 5.4pt"><p class=MsoNormal align=right style="text-align:right"><b>Amount</b></p></td></tr>
<tr><td width=200 valign=top style="width:150pt;border:solid #A6A6A6 1.0pt;border-top:none;padding:0cm 5.4pt 0cm 5.4pt"><p class=MsoNormal>Licences</p></td>
<td width=100 valign=top style="width:75pt;border-top:none;border-left:none;border-bottom:solid #A6A6A6 1.0pt;border-right:solid #A6A6A6 1.0pt;padding:0cm 5.4pt 0cm 5.4pt"><p class="MsoNormal amount">1,200.00</p></td></tr>
</table>
<p class=MsoNormal>&nbsp;</p>
<p class=Signature>Ben Example<br>Finance team</p>
<p class=MsoNormal>&nbsp;</p>
<div style="border:none;border-top:solid #E1E1E1 1.0pt;padding:3.0pt 0cm 0cm 0cm">
<p class=MsoNormal><b>From:</b> Anna &lt;anna@example.test&gt;<br><b>Sent:</b> Monday, 2 December 2024 09:12<br><b>Subject:</b> Figures</p>
</div>
<blockquote style="border:none;border-left:solid #CCCCCC 1.0pt;padding:0cm 0cm 0cm 6.0pt;margin-left:4.8pt;margin-right:0cm">
<p class=MsoNormal>Could you send the figures?</p>
</blockquote>
</div></body></html>`;
