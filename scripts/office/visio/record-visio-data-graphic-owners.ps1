# What Visio 16 makes of a shape that gets a data graphic: a plain shape, instances of a stencil
# master, a group and an instance of a group master (data-graphic-owners-native.md).
# Without -CoreOutputPath: original.vsdx, native.vsdx where Visio linked the shapes to data and so
# gave them graphics of its own, and native.json with what changed on each owner. With it: opens a drawing in which ooxml-core gave the shapes of
# original.vsdx graphics, reads them, changes data and widths in Visio, reads them again, and
# saves the drawing as resaved.vsdx.
param(
 [string]$OutputDirectory=(Join-Path $env:TEMP ('visio-data-graphic-owners-'+[guid]::NewGuid().ToString('N'))),
 [string]$CoreOutputPath
)
$ErrorActionPreference='Stop'
$directory=[IO.Path]::GetFullPath($OutputDirectory)
New-Item -ItemType Directory -Force -Path $directory|Out-Null
$app=New-Object -ComObject Visio.InvisibleApp
$document=$null
function Read-Page($path){
 Add-Type -AssemblyName System.IO.Compression.FileSystem
 $zip=[IO.Compression.ZipFile]::OpenRead($path)
 try{$reader=New-Object IO.StreamReader($zip.GetEntry('visio/pages/page1.xml').Open());[xml]$reader.ReadToEnd()}finally{$zip.Dispose()}
}
function Read-Owner($page,$id){
 $shape=$page.PageContents.Shapes.Shape|Where-Object{$_.ID -eq "$id"}
 $user=@($shape.Section|Where-Object{$_.N -eq 'User'})
 [ordered]@{
  id="$id";type=$shape.Type;master=$shape.Master
  cells=@($shape.Cell|ForEach-Object{"$($_.N)=$($_.V)$(if($_.F){' '+$_.F})"})
  user=@($user.Row|Where-Object{$_}|ForEach-Object{$_.N})
  text=$(if($shape.Text -is [string]){$shape.Text}else{$shape.Text.'#text'})
  members=@($shape.Shapes.Shape|Where-Object{$_}|ForEach-Object{[ordered]@{type=$_.Type;ownMaster=[bool]$_.Master;masterShape=$_.MasterShape}})
 }
}
try {
 $app.AlertResponse=7
 if($CoreOutputPath){
  $document=$app.Documents.OpenEx([IO.Path]::GetFullPath($CoreOutputPath),8);$page=$document.Pages.Item(1)
  $page.Export((Join-Path $directory 'core.png'))
  $document.SaveAs((Join-Path $directory 'resaved.vsdx'))|Out-Null
  $read={
   foreach($shape in $page.Shapes){foreach($part in $shape.Shapes){if($part.IsDataGraphicCallout){
    [ordered]@{
     owner=$shape.ID;graphic=$shape.DataGraphic.NameU;callout=$part.Master.NameU;text=$part.Characters.Text
     x=[Math]::Round($part.CellsU('PinX').ResultIU,4);y=[Math]::Round($part.CellsU('PinY').ResultIU,4)
     share=$(if($part.CellExistsU('User.PercentFilled',0)){[Math]::Round($part.CellsU('User.PercentFilled').ResultIU,4)})
     fill=$(if($part.CellsU('FillPattern').ResultIU){$part.CellsU('FillForegnd').FormulaU})
     hidden=(@(for($path=0;$path -lt $part.GeometryCount;$path++){[int]$part.CellsSRC(10+$path,0,2).ResultIU}) -join '')
     right=[Math]::Round((@(for($path=0;$path -lt $part.GeometryCount;$path++){for($row=1;$row -lt $part.RowCount(10+$path);$row++){$part.CellsSRC(10+$path,$row,0).ResultIU}})|Measure-Object -Sum).Sum,4)
    }}}}
  }
  $before=@(& $read)
  foreach($shape in $page.Shapes){if($shape.CellExistsU('Prop.Cost',0)){$shape.CellsU('Prop.Cost').FormulaU='20';$shape.CellsU('Width').FormulaU='1.8 in'}}
  $after=@(& $read)
  [ordered]@{version=$app.Version;before=$before;after=$after}|ConvertTo-Json -Depth 5|Set-Content -Encoding utf8 -LiteralPath (Join-Path $directory 'core.json')
  foreach($row in $before+$after){Write-Output (($row.Values|ForEach-Object{"$_"}) -join ' | ')}
  return
 }
 $document=$app.Documents.Add('');$document.Creator='';$document.Company='';$page=$document.Pages.Item(1)
 function Add-Cost($shape){[void]$shape.AddNamedRow(243,'Cost',0);$shape.CellsU('Prop.Cost').FormulaU='70';$shape.CellsU('Prop.Cost.Type').FormulaU='2';$shape.CellsU('Prop.Cost.Label').FormulaU='"Cost"'}
 function Add-Group{$left=$page.DrawRectangle(0,0,1,1);$right=$page.DrawOval(1,0,2,1);$chosen=$page.CreateSelection(0);$chosen.Select($left,2);$chosen.Select($right,2);$group=$chosen.Group();Add-Cost $group;$group}
 $plain=$page.DrawRectangle(0.5,7,2.5,8);Add-Cost $plain
 $card=$page.DrawRectangle(0,0,2,1);Add-Cost $card;$card.Text='Card text';$card.CellsU('FillForegnd').FormulaU='RGB(200,220,255)'
 $master=$document.Masters.Drop($card,0,0);$master.Name='Card';$card.Delete()
 $first=$page.Drop($master,4,7.5)
 $second=$page.Drop($master,4,5.5);$second.Text='Own text';$second.CellsU('FillForegnd').FormulaU='RGB(255,220,200)';$second.CellsU('Width').FormulaU='1.5 in';$second.CellsU('Prop.Cost').FormulaU='30'
 $group=Add-Group;$group.CellsU('PinX').FormulaU='1.5 in';$group.CellsU('PinY').FormulaU='5 in'
 $pair=Add-Group;$pairMaster=$document.Masters.Drop($pair,0,0);$pairMaster.Name='Pair';$pair.Delete();$third=$page.Drop($pairMaster,4,3)
 $line=$page.Drop($app.ConnectorToolDataObject,1,1);$line.CellsU('BeginX').GlueTo($plain.CellsU('PinX'));$line.CellsU('EndX').GlueTo($first.CellsU('PinX'))
 $document.SaveAs((Join-Path $directory 'original.vsdx'))|Out-Null
 $rows=@'
<xml xmlns:s='uuid:BDC6E3F0-6DA3-11d1-A2A3-00AA00C14882' xmlns:dt='uuid:C2F41010-65B3-11d1-A29F-00AA00C14882' xmlns:rs='urn:schemas-microsoft-com:rowset' xmlns:z='#RowsetSchema'>
<s:Schema id='RowsetSchema'><s:ElementType name='row' content='eltOnly' rs:updatable='true'>
<s:AttributeType name='c0' rs:name='Cost' rs:number='1' rs:nullable='true'><s:datatype dt:type='float' dt:maxLength='8' rs:precision='15' rs:fixedlength='true'/></s:AttributeType>
<s:extends type='rs:rowbase'/></s:ElementType></s:Schema><rs:data><z:row c0='70'/><z:row c0='30'/></rs:data></xml>
'@
 $recordset=$document.DataRecordsets.AddFromXML($rows,0,'Values');$ids=$recordset.GetDataRowIDs('')
 $owners=@($plain,$first,$second,$group,$third)
 foreach($owner in $owners){$owner.LinkToData($recordset.ID,$ids[$(if($owner.ID -eq $second.ID){1}else{0})],$true)}
 $document.SaveAs((Join-Path $directory 'native.vsdx'))|Out-Null;$page.Export((Join-Path $directory 'native.png'))
 $numbers=@($owners|ForEach-Object{$_.ID})
 $document.Saved=$true;$document.Close();$document=$null
 $evidence=[ordered]@{version=$app.Version;owners=@()}
 $before=Read-Page (Join-Path $directory 'original.vsdx');$after=Read-Page (Join-Path $directory 'native.vsdx')
 foreach($id in $numbers){$evidence.owners+=[ordered]@{before=(Read-Owner $before $id);after=(Read-Owner $after $id)}}
 $evidence|ConvertTo-Json -Depth 8|Set-Content -Encoding utf8 -LiteralPath (Join-Path $directory 'native.json')
} finally {if($document){$document.Saved=$true;$document.Close()};$app.Quit();[void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)}
Write-Output $directory
