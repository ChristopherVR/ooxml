# How Visio 16 saves and reads the formats of part of a text (partial-formats-native.md).
# Without -CoreOutputPath: original.vsdx holds shapes and stencil instances, native.vsdx the same
# after the edits in evidence.json, which also has the format of every character after reopening.
# With it: opens a drawing that ooxml-core made from original.vsdx with the same edits and compares
# every character. other.vsdx has rows and markers that Visio never saves so. No window, clipboard or keystrokes are used.
param(
 [string]$OutputDirectory=(Join-Path $env:TEMP ('visio-partial-formats-'+[guid]::NewGuid().ToString('N'))),
 [string]$CoreOutputPath
)
$ErrorActionPreference='Stop'
$directory=[IO.Path]::GetFullPath($OutputDirectory)
New-Item -ItemType Directory -Force -Path $directory|Out-Null
$app=New-Object -ComObject Visio.InvisibleApp
$document=$null
function Select-Characters($shape,$start,$end){$range=$shape.Characters;$range.Begin=[int]$start;$range.End=[int]$end;$range}
function Read-Style($shape,$at){[int]$shape.CellsSRC(3,(Select-Characters $shape $at ($at+1)).CharPropsRow(0),2).ResultIU}
function Read-Text($shape){
 # Runs of equal format as [length, style bits, size in points, color, alignment].
 $text=[string]$shape.Text;$runs=[Collections.Generic.List[object]]::new();$last=''
 for($at=0;$at -lt $text.Length;$at++){
  $range=Select-Characters $shape $at ($at+1);$row=$range.CharPropsRow(0);$paragraph=$range.ParaPropsRow(0)
  $format=@([int]$shape.CellsSRC(3,$row,2).ResultIU,[math]::Round($shape.CellsSRC(3,$row,7).Result('pt'),2),$shape.CellsSRC(3,$row,1).ResultStrU(0),[int]$shape.CellsSRC(4,$paragraph,6).ResultIU)
  $key=$format -join '|'
  if($key -eq $last){$runs[$runs.Count-1][0]++}else{$runs.Add(@(1)+$format);$last=$key}
 }
 [ordered]@{text=$text;runs=$runs.ToArray()}
}
function Open-Drawing($path){$app.Documents.OpenEx([IO.Path]::GetFullPath($path),202)}
try {
 $app.AlertResponse=7;$app.EventsEnabled=0
 if($CoreOutputPath){
  $evidence=Get-Content -Raw -LiteralPath (Join-Path $directory 'evidence.json')|ConvertFrom-Json
  $document=Open-Drawing $CoreOutputPath;$wrong=0
  foreach($case in $evidence.cases){
   $actual=Read-Text $document.Pages.Item(1).Shapes.ItemFromID([int]$case.shape)|ConvertTo-Json -Depth 6 -Compress
   $expected=$case.native|ConvertTo-Json -Depth 6 -Compress
   if($actual -cne $expected){$wrong++;Write-Output "DIFFERENT $($case.name)`n  Visio $expected`n  ours  $actual"}
  }
  $document.Pages.Item(1).Export((Join-Path $directory 'core.png'))
  Write-Output "$($evidence.cases.Count-$wrong) of $($evidence.cases.Count) texts are as after the edit in Visio $($app.Version)."
  return
 }
 $document=$app.Documents.Add('');$document.Creator='';$document.Company='';$page=$document.Pages.Item(1)
 $page.PageSheet.CellsU('PageWidth').FormulaU='11 in';$page.PageSheet.CellsU('PageHeight').FormulaU='8.5 in'
 function Add-Box($text){
  $shape=$page.DrawRectangle(0,0,2,0.9);$shape.Text=$text
  $shape.CellsU('Char.Font').FormulaU='FONT("Arial")';$shape.CellsU('Char.Size').FormulaU='11 pt';$shape.CellsU('Char.Color').FormulaU='RGB(200,0,0)';$shape.CellsU('Para.HorzAlign').FormulaU='0'
  $shape
 }
 function Add-Formats($shape){
  (Select-Characters $shape 2 4).CharProps(2)=[int16]2
  $range=Select-Characters $shape 7 9;$range.CharProps(2)=[int16]4;$range.CharProps(7)=[int16]18
  (Select-Characters $shape 7 11).ParaProps(6)=[int16]2
 }
 $one="Text Tab`nmore";$many="abCD z`nEFgh"
 $box=Add-Box $one;$plain=$document.Masters.Drop($box,0,0);$plain.Name='One format';$box.Delete()
 $box=Add-Box $many;Add-Formats $box;$rich=$document.Masters.Drop($box,0,0);$rich.Name='Several formats';$box.Delete()
 # source, name, edits: c = characters (style bits or size), p = alignment of the paragraphs, t = all of the text.
 $specs=@(
  @('plain','bold first',@(@{c=@(0,2);bold=$true})),
  @('plain','bold middle',@(@{c=@(3,5);bold=$true})),
  @('plain','bold last',@(@{c=@(9,13);bold=$true})),
  @('plain','two parts',@(@{c=@(0,2);bold=$true},@{c=@(5,8);size=20})),
  @('plain','overlap',@(@{c=@(0,6);bold=$true},@{c=@(3,11);italic=$true})),
  @('plain','second paragraph',@(@{p=@(9,13);align=2})),
  @('plain','first paragraph',@(@{p=@(0,3);align=1})),
  @('rich','across formats',@(@{c=@(3,8);italic=$true})),
  @('rich','new text',@(@{t='New words'})),
  @('rich','first bold',@(@{c=@(0,1);bold=$true})),
  @('rich','both kinds',@(@{c=@(9,11);size=8},@{p=@(0,2);align=1})),
  @('own','bold first',@(@{c=@(0,2);bold=$true})),
  @('own','bold middle',@(@{c=@(3,5);bold=$true})),
  @('own','second paragraph',@(@{p=@(9,13);align=2})),
  @('own rich','across formats',@(@{c=@(3,8);italic=$true})),
  @('own rich','new text',@(@{t='New words'})),
  @('own rich','untouched',@())
 )
 $cases=@()
 foreach($spec in $specs){
  [double]$x=1.3+2.7*($cases.Count%4);[double]$y=7.7-1.3*[math]::Floor($cases.Count/4)
  switch($spec[0]){
   'plain'{$shape=$page.Drop($plain,$x,$y)}
   'rich'{$shape=$page.Drop($rich,$x,$y)}
   default{$shape=Add-Box $(if($spec[0] -eq 'own'){$one}else{$many});if($spec[0] -eq 'own rich'){Add-Formats $shape};$shape.CellsU('PinX').ResultIU=$x;$shape.CellsU('PinY').ResultIU=$y}
  }
  $cases+=[ordered]@{name="$($spec[0]): $($spec[1])";shape=[string]$shape.ID;edits=@($spec[2])}
 }
 $document.SaveAs((Join-Path $directory 'original.vsdx'))|Out-Null
 foreach($case in $cases){
  $shape=$page.Shapes.ItemFromID([int]$case.shape)
  foreach($edit in $case.edits){
   if($edit.t){$shape.Text=[string]$edit.t}
   elseif($edit.p){(Select-Characters $shape $edit.p[0] $edit.p[1]).ParaProps(6)=[int16]$edit.align}
   elseif($edit.size){(Select-Characters $shape $edit.c[0] $edit.c[1]).CharProps(7)=[int16]$edit.size}
   else{
    # A style bit is added to the ones a character has, as the buttons do.
    $bit=if($edit.bold){1}else{2}
    for($at=$edit.c[0];$at -lt $edit.c[1];$at=$end){
     $style=Read-Style $shape $at;$end=$at+1
     while($end -lt $edit.c[1] -and (Read-Style $shape $end) -eq $style){$end++}
     (Select-Characters $shape $at $end).CharProps(2)=[int16]($style -bor $bit)
    }
   }
  }
 }
 $document.SaveAs((Join-Path $directory 'native.vsdx'))|Out-Null
 $document.Saved=$true;$document.Close();$document=Open-Drawing (Join-Path $directory 'native.vsdx')
 foreach($case in $cases){$case.native=Read-Text $document.Pages.Item(1).Shapes.ItemFromID([int]$case.shape)}
 $document.Pages.Item(1).Export((Join-Path $directory 'native.png'))
 $document.Saved=$true;$document.Close();$document=$null
 # Rows and markers as Visio does not save them but reads them: other.vsdx, from native.vsdx.
 function Row($index,$cells,$section='Character'){
  $all=if($section -eq 'Character'){[ordered]@{Font='Arial';Color='#c80000';Style='0';Case='0';Pos='0';FontScale='1';Size='0.1527777777777778';DblUnderline='0';Overline='0';Strikethru='0';DoubleStrikethrough='0';Letterspace='0';ColorTrans='0'}}
   else{[ordered]@{IndFirst='0';IndLeft='0';IndRight='0';SpLine='-1.2';SpBefore='0';SpAfter='0';HorzAlign='0';Bullet='0';BulletFontSize='-1'}}
  foreach($name in $cells.Keys){$all[$name]=[string]$cells[$name]}
  "<Row IX='$index'>$(-join($all.GetEnumerator()|ForEach-Object{"<Cell N='$($_.Key)' V='$($_.Value)'/>"}))</Row>"
 }
 $first="<Row IX='0'><Cell N='Font' V='Arial'/><Cell N='Color' V='#c80000'/><Cell N='Size' V='0.1527777777777778'/></Row>"
 $bold="<Row IX='1'><Cell N='Style' V='1'/></Row>"
 $other=@(
  @('own','later row with a style only',"$first$bold",'',"<cp IX='0'/>Text<cp IX='1'/> Tab`n"),
  @('own','later row first',"$first$(Row 1 @{Style=1})",'',"<cp IX='1'/>Te<cp IX='0'/>xt Tab`n"),
  @('own','later row first, with a style only',"$first$bold",'',"<cp IX='1'/>Te<cp IX='0'/>xt Tab`n"),
  @('own','a row used twice',"$first$(Row 1 @{Style=1})",'',"<cp IX='0'/>Tex<cp IX='1'/>t <cp IX='0'/>Tab`n"),
  @('own','a number left out',"$first$(Row 1 @{Style=1})$(Row 2 @{Style=2;Color='#0000c8'})",'',"<cp IX='0'/>Tex<cp IX='2'/>t Tab`n"),
  @('own','only a later row',"$first$(Row 1 @{Style=1})$(Row 2 @{Style=2;Color='#0000c8'})",'',"<cp IX='1'/>Text<cp IX='2'/> Tab`n"),
  @('own','paragraphs in reverse',$first,"$(Row 0 @{HorzAlign=0} 'Paragraph')$(Row 1 @{HorzAlign=2} 'Paragraph')","<pp IX='1'/>One`n<pp IX='0'/>second`n"),
  @('rich','no markers over formats','','',"New words here`n")
 )
 $file=Join-Path $directory 'other.vsdx';Copy-Item -Force (Join-Path $directory 'native.vsdx') $file
 $zip=[IO.Compression.ZipFile]::Open($file,'Update');$others=@()
 try{
  $entry=$zip.GetEntry('visio/pages/page1.xml');$xml=[xml]::new();$xml.PreserveWhitespace=$true
  $stream=$entry.Open();$xml.Load($stream);$stream.Dispose()
  $shapes=@($xml.DocumentElement.GetElementsByTagName('Shape'))
  $free=@{own=@($cases|Where-Object{$_.name -like 'own:*' -or $_.name -like 'own rich:*' -or $_.name -like 'plain:*'}|Select-Object -Last 7);rich=@($cases|Where-Object{$_.name -like 'rich:*'})}
  $used=@{own=0;rich=0};$kept=@()
  foreach($spec in $other){
   $id=$free[$spec[0]][$used[$spec[0]]++].shape;$kept+=$id
   $node=$shapes|Where-Object{$_.GetAttribute('ID') -eq $id}
   foreach($child in @($node.ChildNodes)){if($child.LocalName -eq 'Text' -or ($child.LocalName -eq 'Section' -and $child.GetAttribute('N') -in 'Character','Paragraph','Tabs')){[void]$node.RemoveChild($child)}}
   $new=$xml.CreateDocumentFragment();$markup=''
   if($spec[2]){$markup+="<Section N='Character'>$($spec[2])</Section>"};if($spec[3]){$markup+="<Section N='Paragraph'>$($spec[3])</Section>"}
   $holder=[xml]::new();$holder.PreserveWhitespace=$true;$holder.LoadXml("<x xmlns='$($node.NamespaceURI)'>$markup<Text>$($spec[4])</Text></x>")
   foreach($child in @($holder.DocumentElement.ChildNodes)){[void]$node.AppendChild($xml.ImportNode($child,$true))}
   $others+=[ordered]@{name="$($spec[0]): $($spec[1])";shape=$id}
  }
  foreach($node in $shapes){if($node.GetAttribute('ID') -notin $kept){[void]$node.ParentNode.RemoveChild($node)}}
  $entry.Delete();$stream=$zip.CreateEntry('visio/pages/page1.xml').Open();$xml.Save($stream);$stream.Dispose()
 }finally{$zip.Dispose()}
 $document=Open-Drawing $file
 # CharPropsRow counts runs and not rows, so the picture and not a reading tells the formats here.
 $document.Pages.Item(1).Export((Join-Path $directory 'other.png'))
 [ordered]@{version=$app.Version;cases=$cases;others=$others}|ConvertTo-Json -Depth 12|Set-Content -LiteralPath (Join-Path $directory 'evidence.json') -Encoding utf8
}finally{if($document){$document.Saved=$true;$document.Close();[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($document)};$app.Quit();[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)}
Write-Output $directory
