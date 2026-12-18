param([Parameter(Mandatory)][string]$Job)
$ErrorActionPreference='Stop'
$root=Split-Path (Resolve-Path -LiteralPath $Job).Path
if($root -match '["%$;]'){throw 'Use a simple output path'}
$j=Get-Content -LiteralPath $Job -Raw -Encoding UTF8 | ConvertFrom-Json
function Invoke-OriginLine([string]$line){
 if(!$o.Execute($line)){throw "Origin failed: $line"}
}
function Confirm-Page($name){
 if($name -notmatch '^[a-zA-Z][a-zA-Z0-9]*$'){throw 'Invalid page'}
 Invoke-OriginLine "win -a $name;"
 if($o.LTStr('%H') -ne $name){throw "Missing $name"}
}
function Set-LabelText($obj,$value){
 if($value -match '[\\"$%;{}\x00-\x1f]'){throw "Check label: $value"}

 Invoke-OriginLine ($obj+'.text$="'+$value+'";')
}
$o=New-Object -ComObject Origin.Application
try{
 "Origin version "+$o.Evaluate('@V')
 foreach($p in $j){
  $id=$p.id
  if($id -notmatch '^fig[0-9]+$'){throw 'Invalid id'}
  $project="$root\$id.opju"
  foreach($ext in 'png','pdf','opju'){if(Test-Path -LiteralPath "$root\$id.$ext"){throw 'Existing output'}}
  $n=$p.rows.Count
  $k=$p.labels.Count
  $a=[double[,]]::new($n,$k)
  for($i=0;$i -lt $n;$i++){for($c=0;$c -lt $k;$c++){$a[$i,$c]=$p.rows[$i][$c]}}
  if($p.template){
   if(!$o.Load($p.template)){throw 'Template load failed'}
   $b=$p.book
   Confirm-Page $b
   Invoke-OriginLine 'page.active=1;'
   if($o.Evaluate('wks.ncols') -ne $k -or $o.Evaluate('wks.maxRows') -ne $n){throw 'Template data shape mismatch'}
  }else{
   Invoke-OriginLine 'doc -s;doc -n;'
   Invoke-OriginLine "newbook;wks.ncols=$k;"
   $b=$o.LTStr('%H')
  }
  if(!$o.PutWorksheet($b,$a,0,0)){throw 'Data write failed'}
  if($p.template){
   Invoke-OriginLine 'run -p au; doc -uw;'
   $g=$p.graph
   Confirm-Page $g
   Invoke-OriginLine 'layer -a;'
  }else{
   $code=@{line=200;scatter=201;points=202;column=203}[$p.kind]
   if(!$code){throw 'Unknown plot'}
   if($p.fit){$code=202}
   $ys=if($k -eq 2){'2'}else{"2:$k"}
   Invoke-OriginLine "plotxy iy:=(1,$ys) plot:=$code;"
   $g=$o.LTStr('%H')
   if($g -eq $b){throw 'No graph'}
   Invoke-OriginLine 'layer -gu 1;'
   for($c=1;$c -lt $k;$c++){
    $rgb=$p.palette[($c-1)%$p.palette.Count]
    if($rgb -notmatch '^[0-9a-f]{6}$'){throw 'Invalid color'}
    $color=16777216+[Convert]::ToInt32(($rgb.Substring(4,2)+$rgb.Substring(2,2)+$rgb.Substring(0,2)),16)
    Invoke-OriginLine "layer.plot=$c;set %C -c $color;"
    if($p.fit -or $p.kind -in 'line','points'){Invoke-OriginLine 'set %C -w 1000;'}
    if($p.fit -and $c -eq 1){Invoke-OriginLine 'set %C -l 0;'}
    if($p.fit -and $c -eq 2){Invoke-OriginLine 'set %C -k 0;'}
   }
  }
  Set-LabelText 'xb' $p.labels[0]
  Set-LabelText 'yl' $p.ylabel
  if($k -gt 2){
   $lines=foreach($c in 1..($k-1)){
    if($p.labels[$c] -match '[\\"$%;{}\x00-\x1f]'){throw 'Check legend'}
    "\l($c) "+$p.labels[$c]
   }
   Invoke-OriginLine ('legend.text$="'+($lines -join "`n")+'";')
   if(!$p.template){Invoke-OriginLine 'legend.x=layer.x.from+0.58*(layer.x.to-layer.x.from);'}
  }else{Invoke-OriginLine 'label -r legend;'}
  if(!$o.Save($project)){throw 'Save failed'}
  if(!$o.Load($project)){throw 'Reopen failed'}
  Confirm-Page $b
  foreach($i in @(1,[int][math]::Ceiling($n/2),$n)){
   foreach($c in 1..$k){
    $v=$a[($i-1),($c-1)]
    if([math]::Abs($o.Evaluate("col($c)[$i]")-$v) -gt (1e-10*[math]::Max(1,[math]::Abs($v)))){throw 'Data mismatch'}
   }
  }
  Confirm-Page $g
  foreach($ext in 'png','pdf'){
   $opt=if($ext -eq 'png'){' tr2.PNG.dotsperinch:=600'}else{''}
   Invoke-OriginLine ('expGraph type:='+$ext+' path:="'+$root+'" filename:="'+$id+'" overwrite:=replace'+$opt+';')
   if(!(Test-Path -LiteralPath "$root\$id.$ext")){throw "Missing $ext"}
  }
  "$id $b $g OK"
 }
}finally{$null=$o.Exit()}



