#requires -Version 5.1
<#
.SYNOPSIS
Read-only TMC check (DIR-7201). Shows which projects conform: for every truss, the truss match code
(TMC) in the .tdlTruss file must agree with the database, both now and at the backup.
.DESCRIPTION
Per database it reads two codes:
  DB TMC    ComponentTruss.TrussMatchCode            (the truss as it is in that database)
  Sent TMC  Component.SentToEngineeringTrussMatchCode (recorded when the truss was sent and sealed)
From the archives it reads the TMC inside Trusses/<name>.tdlTruss (the file Job Processor sends)
and the file's MD5, which Director compares with ComponentHeader.TrussFileCheckSum.

Archives: backup = the .csdproj whose timestamp equals the backup database's Project.FilesCheckInId;
current = the one that equals the current database's FilesCheckInId.

Project states:
  Inconsistent now        a current .tdlTruss and the current database disagree (TMC, checksum or a missing truss)
  Inconsistent at backup  a backup-time .tdlTruss and the backup database disagreed on the TMC
  Not comparable          the check could not be made (no matching archive, project missing from a database,
                          TMC not readable in the files)
  Conform                 none of the above

Writes index.html (one row per project), projects\<project>.html (one row per truss) and all-trusses.csv.
Nothing is written to the databases or the archives.
.EXAMPLE
.\csdirector-database-tmc-check.ps1
.EXAMPLE
.\csdirector-database-tmc-check.ps1 -BackupDatabase CSDatabaseServer1025 -ProjectId S-1054,S-1193
.EXAMPLE
.\csdirector-database-tmc-check.ps1 -TmcXmlName MatchCode
#>
[CmdletBinding()]
param(
 [string]$ProjectsRoot='C:\SST\Server\Projects',
 [string]$Server='.\SST',
 [string]$Database='CSDatabaseServer',
 [string]$BackupDatabase,
 [string]$SqlUser,
 [string[]]$ProjectId,
 [string]$OutputDirectory=(Join-Path (Get-Location).Path 'output-tmc-check'),
 [string]$TmcXmlName='TrussMatchCode',
 [ValidatePattern('^\d+(\.\d+){0,3}$')][string]$LegacyCutoffVersion='2024.7.2.7',
 [ValidateRange(0,2147483647)][int]$Limit=0
)
$ErrorActionPreference='Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem
$Inv=[Globalization.CultureInfo]::InvariantCulture

# Project states, in sort order.
$States=[ordered]@{
 'Now'      =@('Inconsistent now','bad','At least one current .tdlTruss and the current database disagree: TMC, file checksum, or a truss missing on one side. Job Processor sends the file; Director shows the database.')
 'Backup'   =@('Inconsistent at backup','bad','At least one .tdlTruss from the backup check-in had a different TMC than the backup database (the A65 pattern). CS Engineer may already hold the file code.')
 'NC'       =@('Not comparable','na','The check could not be made: no archive matches a check-in, the project is missing from a database, or the TMC could not be read from the files. What''s off says which.')
 'Conform'  =@('Conform','ok','Every .tdlTruss agrees with its database, now and at the backup.')
}
# Truss issues (facts that make a project inconsistent).
$IssueText=[ordered]@{
 'NowTmc'=@('file TMC differs from DB','file TMC differs from DB')
 'NowSum'=@('file checksum differs from DB','file checksum differs from DB')
 'NoFile'=@('missing from the current archive','missing from the current archive')
 'NoDb'  =@('in the archive but not in the current DB','in the archive but not in the current DB')
 'BkTmc' =@('file TMC differed from DB at backup','file TMC differed from DB at backup')
}
$StateText=@{
 'match'='same';'differ'='differs';'unknown'='unknown';'no file'='no file';'no db'='not in DB';'na'='-';'legacy'='before 2024.r7'
 'shown'='shown';'hidden'='hidden';'none'='none';'same'='same';'changed'='changed'
}

# ----------------------------------------------------------------------------------------------
# Small helpers
# ----------------------------------------------------------------------------------------------
function Esc($s){[Net.WebUtility]::HtmlEncode([string]$s)}
function SafeName($n){$s=[regex]::Replace([string]$n,'[^A-Za-z0-9._-]+','_');if($s.Length -gt 80){$s=$s.Substring(0,80)};$s}
function WriteText($path,$text){[IO.File]::WriteAllText($path,$text,[Text.UTF8Encoding]::new($false))}
function IsNull($v){return ($null -eq $v -or $v -is [DBNull])}
function NormTmc($v){if(IsNull $v){return $null};$s=([string]$v).Trim();if($s -eq ''){return $null};return $s}
function NormSum($v){
 if(IsNull $v){return $null}
 if($v -is [byte[]]){$s=[BitConverter]::ToString($v)}else{$s=[string]$v}
 $s=($s -replace '[-\s]','').ToUpperInvariant()
 if($s -eq ''){return $null};return $s
}
function SameText($a,$b){[string]::Equals([string]$a,[string]$b,[StringComparison]::OrdinalIgnoreCase)}
function FormatSeq($v){
 if(IsNull $v){return $null}
 $d=[double]$v
 if([math]::Floor($d) -eq $d){return ([long]$d).ToString($Inv)}
 return $d.ToString($Inv)
}
function FormatDate($v){if(IsNull $v){return $null};return ([datetime]$v).ToString('yyyy-MM-dd HH:mm',$Inv)}
function CsvLine($vals){
 ($vals | ForEach-Object {$s=[string]$_;if($s -match '[",\r\n]'){'"'+$s.Replace('"','""')+'"'}else{$s}}) -join ','
}
# Same version parsing as the insights script: four numeric parts, missing parts are 0.
function ParseVer($s){
 if($null -eq $s){return $null}
 $parts=([string]$s).Trim().Split('.')
 if($parts.Count -gt 4){$parts=$parts[0..3]}
 [decimal]$key=0;$k=0
 foreach($x in $parts){$i=0;if(-not [int]::TryParse($x,[ref]$i)){return $null};$key=$key*1000000+$i;$k++}
 while($k -lt 4){$key=$key*1000000;$k++}
 return $key
}
$CutoffKey=ParseVer $LegacyCutoffVersion

# ----------------------------------------------------------------------------------------------
# Archives and .tdlTruss files
# ----------------------------------------------------------------------------------------------
function Get-ProjectArchives([string]$folder){
 $list=@()
 if(-not $folder -or -not (Test-Path -LiteralPath $folder -PathType Container)){return ,$list}
 foreach($f in (Get-ChildItem -LiteralPath $folder -Filter '*.csdproj' -File)){
  if($f.Name -match '^Attachments?_'){continue}
  $m=[regex]::Match($f.Name,'_(\d{14})')
  $list+=[pscustomobject]@{Path=$f.FullName;Name=$f.Name;Ts=$(if($m.Success){$m.Groups[1].Value}else{$null})}
 }
 $sorted=@($list | Sort-Object @{Expression={[string]$_.Ts}},Name)
 return ,$sorted
}

# Backup: exact check-in match only. Current: exact match, else the latest (flagged as not exact).
function Select-Archive($archives,$checkIn,[string]$side){
 $ci=[string]$checkIn
 if($archives.Count -eq 0){return [pscustomobject]@{Archive=$null;Exact=$false;How='no .csdproj in the project folder'}}
 if($ci){
  $exact=@($archives | Where-Object {$_.Ts -eq $ci})
  if($exact.Count){return [pscustomobject]@{Archive=$exact[$exact.Count-1];Exact=$true;How='matches the '+$side+' check-in'}}
 }
 $what=if($ci){'no archive matches the '+$side+' check-in '+$ci}else{'the '+$side+' check-in is unknown'}
 if($side -eq 'current'){return [pscustomobject]@{Archive=$archives[$archives.Count-1];Exact=$false;How=$what+' (latest archive shown)'}}
 return [pscustomobject]@{Archive=$null;Exact=$false;How=$what}
}

function New-XmlSettings{
 $s=[Xml.XmlReaderSettings]::new()
 $s.DtdProcessing=[Xml.DtdProcessing]::Ignore;$s.XmlResolver=$null;$s.IgnoreComments=$true;$s.IgnoreWhitespace=$true
 return $s
}

# Reads every element or attribute named $tmcName (case-insensitive, any depth).
function Read-TdlTmc([byte[]]$bytes,[string]$tmcName){
 $values=[Collections.Generic.List[string]]::new()
 $err=$null
 $ms=[IO.MemoryStream]::new($bytes)
 try{
  $r=[Xml.XmlReader]::Create($ms,(New-XmlSettings))
  try{
   while($r.Read()){
    if($r.NodeType -ne [Xml.XmlNodeType]::Element){continue}
    $isMatch=[string]::Equals($r.LocalName,$tmcName,[StringComparison]::OrdinalIgnoreCase)
    $empty=$r.IsEmptyElement
    if($r.HasAttributes){
     while($r.MoveToNextAttribute()){
      if([string]::Equals($r.LocalName,$tmcName,[StringComparison]::OrdinalIgnoreCase)){$v=$r.Value.Trim();if($v){$values.Add($v)}}
     }
     [void]$r.MoveToElement()
    }
    if($isMatch -and -not $empty){
     $depth=$r.Depth;$sb=[Text.StringBuilder]::new()
     while($r.Read()){
      if($r.NodeType -eq [Xml.XmlNodeType]::EndElement -and $r.Depth -eq $depth){break}
      if($r.NodeType -eq [Xml.XmlNodeType]::Text -or $r.NodeType -eq [Xml.XmlNodeType]::CDATA){[void]$sb.Append($r.Value)}
     }
     $v=$sb.ToString().Trim();if($v){$values.Add($v)}
    }
   }
  }finally{$r.Dispose()}
 }catch [Xml.XmlException]{$err='not readable as XML'}
 finally{$ms.Dispose()}
 $distinct=@($values | Sort-Object -Unique)
 $first=$null;if($values.Count){$first=$values[0]}
 return [pscustomobject]@{Value=$first;Distinct=$distinct.Count;Error=$err}
}

# Element and attribute names that contain "match" (names only, never values).
function Get-XmlNameHints([byte[]]$bytes){
 $names=[Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
 $ms=[IO.MemoryStream]::new($bytes)
 try{
  $r=[Xml.XmlReader]::Create($ms,(New-XmlSettings))
  try{
   while($r.Read()){
    if($r.NodeType -ne [Xml.XmlNodeType]::Element){continue}
    if($r.LocalName -match '(?i)match'){[void]$names.Add($r.LocalName)}
    if($r.HasAttributes){while($r.MoveToNextAttribute()){if($r.LocalName -match '(?i)match'){[void]$names.Add('@'+$r.LocalName)}};[void]$r.MoveToElement()}
   }
  }finally{$r.Dispose()}
 }catch{}finally{$ms.Dispose()}
 return ,@($names)
}

function ReadEntryBytes($entry){
 $s=$entry.Open();$ms=[IO.MemoryStream]::new()
 try{$s.CopyTo($ms)}finally{$s.Dispose()}
 return ,$ms.ToArray()
}

$script:Stats=@{FilesRead=0;TmcFound=0;TmcMissing=0;XmlErrors=0}
$script:NameHints=[Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
$script:HintFiles=0

function Read-ArchiveTrusses([string]$path,[string]$tmcName){
 $out=[Collections.Generic.Dictionary[string,object]]::new([StringComparer]::OrdinalIgnoreCase)
 $zip=[IO.Compression.ZipFile]::OpenRead($path)
 try{
  foreach($e in $zip.Entries){
   $m=[regex]::Match($e.FullName,'(?i)^Trusses[/\\]([^/\\]+)\.tdlTruss$')
   if(-not $m.Success){continue}
   $name=$m.Groups[1].Value
   $bytes=ReadEntryBytes $e
   $md5=[Security.Cryptography.MD5]::Create()
   try{$sum=([BitConverter]::ToString($md5.ComputeHash($bytes))) -replace '-',''}finally{$md5.Dispose()}
   $t=Read-TdlTmc $bytes $tmcName
   $script:Stats.FilesRead++
   if($t.Error){$script:Stats.XmlErrors++}
   elseif($t.Value){$script:Stats.TmcFound++}
   else{
    $script:Stats.TmcMissing++
    if($script:HintFiles -lt 3){foreach($h in (Get-XmlNameHints $bytes)){[void]$script:NameHints.Add($h)};$script:HintFiles++}
   }
   if($out.ContainsKey($name)){$out[$name].Duplicate=$true;continue}
   $out[$name]=[pscustomobject]@{Md5=$sum;Tmc=$t.Value;Distinct=$t.Distinct;Error=$t.Error;Duplicate=$false}
  }
 }finally{$zip.Dispose()}
 return ,$out
}

# ----------------------------------------------------------------------------------------------
# Per-truss and per-project analysis
# ----------------------------------------------------------------------------------------------
function New-DbRow($r){
 [pscustomobject]@{
  Name=[string]$r['Name']
  Key=$(if(IsNull $r['ComponentHeaderKey']){$null}else{[string]$r['ComponentHeaderKey']})
  CheckSum=NormSum $r['TrussFileCheckSum']
  Tmc=NormTmc $r['TrussMatchCode']
  Sent=NormTmc $r['SentToEngineeringTrussMatchCode']
  Tid=$(if(IsNull $r['RemoteTransactionID']){$null}else{[string]$r['RemoteTransactionID']})
  Seq=FormatSeq $r['EngineeringSequenceNumber']
  SentAt=FormatDate $r['SentToEngineeringDateTime']
  Version=$(if(IsNull $r['AnalysisVersion']){$null}else{[string]$r['AnalysisVersion']})
 }
}

function Get-EngState($row){
 if($null -eq $row){return 'na'}
 if($null -eq $row.Tid -and $null -eq $row.Seq){return 'none'}
 if($row.Sent -and $row.Tmc -and (SameText $row.Sent $row.Tmc)){return 'shown'}
 return 'hidden'
}

function IsLegacy($row){
 if($null -eq $row -or $null -eq $CutoffKey){return $false}
 $k=ParseVer $row.Version
 return ($null -ne $k -and $k -lt $CutoffKey)
}

# File TMC vs DB TMC, and file MD5 vs DB checksum, for one side. [tmcState, sumState]
function Get-FileStates($file,$row,[bool]$archiveRead){
 if(-not $archiveRead -or ($null -eq $file -and $null -eq $row)){return @('na','na')}
 if($null -eq $file){if(IsLegacy $row){return @('legacy','legacy')};return @('no file','no file')}
 if($null -eq $row){return @('no db','no db')}
 $tmc=if($file.Error -or -not $file.Tmc -or -not $row.Tmc){'unknown'}elseif(SameText $file.Tmc $row.Tmc){'match'}else{'differ'}
 $sum=if(-not $row.CheckSum){'unknown'}elseif($file.Md5 -eq $row.CheckSum){'match'}else{'differ'}
 return @($tmc,$sum)
}

function Group-ByName($rows){
 $d=[Collections.Generic.Dictionary[string,object]]::new([StringComparer]::OrdinalIgnoreCase)
 foreach($r in $rows){if(-not $d.ContainsKey($r.Name)){$d[$r.Name]=[Collections.Generic.List[object]]::new()};$d[$r.Name].Add($r)}
 return ,$d
}
function Plural([int]$n,[string]$one){if($n -eq 1){return "1 truss: $one"};return "$n trusses: $one"}

function Invoke-ProjectAnalysis([string]$number,$curRows,$bkRows,$curCheckIn,$bkCheckIn,[bool]$inCurrent,[bool]$inBackup,$archives,$log,[string]$tmcName){
 $bkSel=Select-Archive $archives $bkCheckIn 'backup'
 $curSel=Select-Archive $archives $curCheckIn 'current'
 $readErr=@{}
 $cache=@{}
 $read={param($sel,$label)
  if($null -eq $sel.Archive){return $null}
  $p=$sel.Archive.Path
  if(-not $cache.ContainsKey($p)){
   try{$cache[$p]=Read-ArchiveTrusses $p $tmcName}
   catch{$cache[$p]=$null;$readErr[$label]=$_.Exception.Message}
  }
  return $cache[$p]
 }
 $bkFiles=$null;if($inBackup){$bkFiles=& $read $bkSel 'backup'}
 $curFiles=& $read $curSel 'current'
 $cur=Group-ByName $curRows
 $bk=Group-ByName $bkRows
 $names=[Collections.Generic.SortedSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
 foreach($src in @($cur.Keys,$bk.Keys)){foreach($n in $src){[void]$names.Add($n)}}
 foreach($src in @($curFiles,$bkFiles)){if($src){foreach($n in $src.Keys){[void]$names.Add($n)}}}

 $count=@{NowTmc=0;NowSum=0;NoFile=0;NoDb=0;BkTmc=0;TmcUnread=0}
 $hiddenNow=0
 $trusses=[Collections.Generic.List[object]]::new()
 foreach($name in $names){
  $notes=[Collections.Generic.List[string]]::new()
  $cr=$null;if($cur.ContainsKey($name)){$cr=$cur[$name][0];if($cur[$name].Count -gt 1){$notes.Add('duplicate name in current DB ('+$cur[$name].Count+' rows), first shown')}}
  $br=$null;if($bk.ContainsKey($name)){$br=$bk[$name][0];if($bk[$name].Count -gt 1){$notes.Add('duplicate name in backup DB ('+$bk[$name].Count+' rows), first shown')}}
  $cf=$null;if($curFiles -and $curFiles.ContainsKey($name)){$cf=$curFiles[$name]}
  $bf=$null;if($bkFiles -and $bkFiles.ContainsKey($name)){$bf=$bkFiles[$name]}
  foreach($pair in @(@('current',$cf),@('backup',$bf))){
   $f=$pair[1];if($null -eq $f){continue}
   if($f.Error){$notes.Add($pair[0]+' .tdlTruss '+$f.Error)}
   elseif(-not $f.Tmc){$notes.Add($pair[0]+' .tdlTruss has no '+$tmcName)}
   if($f.Distinct -gt 1){$notes.Add($pair[0]+' .tdlTruss has '+$f.Distinct+' different '+$tmcName+' values, first shown')}
   if($f.Duplicate){$notes.Add($pair[0]+' archive has the .tdlTruss more than once')}
  }
  if($cr -and $br -and $cr.Key -and $br.Key -and -not (SameText $cr.Key $br.Key)){$notes.Add('different ComponentHeaderKey in backup and current (truss re-created?)')}
  $bs=Get-FileStates $bf $br ($null -ne $bkFiles)
  $cs=Get-FileStates $cf $cr ($null -ne $curFiles)
  if($cs[0] -eq 'legacy'){$notes.Add('before '+$LegacyCutoffVersion+', no .tdlTruss expected')}
  $issues=[Collections.Generic.List[string]]::new()
  if($cs[0] -eq 'differ'){$issues.Add('NowTmc');$count.NowTmc++}
  if($cs[1] -eq 'differ'){$issues.Add('NowSum');$count.NowSum++}
  if($cs[0] -eq 'no file'){$issues.Add('NoFile');$count.NoFile++}
  if($cs[0] -eq 'no db'){$issues.Add('NoDb');$count.NoDb++}
  if($bs[0] -eq 'differ'){$issues.Add('BkTmc');$count.BkTmc++}
  foreach($pair in @(@($cf,$cr,$cs[0]),@($bf,$br,$bs[0]))){
   if($pair[2] -eq 'unknown' -and $pair[0] -and ($pair[0].Error -or -not $pair[0].Tmc)){$count.TmcUnread++;break}
  }
  $tmcChange=if($cr -and $br -and $cr.Tmc -and $br.Tmc){if(SameText $cr.Tmc $br.Tmc){'same'}else{'changed'}}else{'na'}
  $logState='';$logText=''
  $key=$null;if($cr){$key=$cr.Key}elseif($br){$key=$br.Key}
  if($key -and $log -and $log.ContainsKey($key)){
   $l=$log[$key]
   if($l.RolledBackAt){$logState='rolled back';$logText='rolled back '+$l.RolledBackAt}else{$logState='active';$logText='restored '+$l.RunAt}
   $logText+=' (sent '+$l.OldSentTmc+' -> '+$l.NewSentTmc+')'
  }
  $curEng=Get-EngState $cr
  if($curEng -eq 'hidden'){$hiddenNow++}
  $trusses.Add([pscustomobject]@{
   Name=$name;Issues=$issues;Notes=$notes
   BkRow=$br;CurRow=$cr;BkFile=$bf;CurFile=$cf
   BkFileTmc=$bs[0];BkFileSum=$bs[1];CurFileTmc=$cs[0];CurFileSum=$cs[1]
   BkEng=Get-EngState $br;CurEng=$curEng
   TmcChange=$tmcChange;LogState=$logState;LogText=$logText
  })
 }

 # What's off: issue counts first, then why a check could not be made.
 $off=[Collections.Generic.List[string]]::new()
 foreach($k in $IssueText.Keys){if($count[$k] -gt 0){$off.Add((Plural $count[$k] $IssueText[$k][0]))}}
 if($count.TmcUnread -gt 0){$off.Add((Plural $count.TmcUnread ('TMC not readable in the .tdlTruss ('+$tmcName+')')))}
 $nowIssues=$count.NowTmc+$count.NowSum+$count.NoFile+$count.NoDb
 $curOk=$inCurrent -and $null -ne $curSel.Archive -and $curSel.Exact -and -not $readErr.ContainsKey('current')
 $bkOk=$inBackup -and $null -ne $bkSel.Archive -and -not $readErr.ContainsKey('backup')
 if(-not $inCurrent){$off.Add('not in the current database')}
 elseif($null -eq $curSel.Archive){$off.Add($curSel.How)}
 elseif(-not $curSel.Exact){$off.Add($curSel.How)}
 if($readErr.ContainsKey('current')){$off.Add('current archive could not be read: '+$readErr['current'])}
 if(-not $inBackup){$off.Add('not in the backup database')}
 elseif($null -eq $bkSel.Archive){$off.Add($bkSel.How)}
 if($readErr.ContainsKey('backup')){$off.Add('backup archive could not be read: '+$readErr['backup'])}

 $state=if(-not $curOk -and ($inCurrent -eq $false -or ($null -ne $curSel.Archive -and -not $curSel.Exact))){'NC'}
  elseif($nowIssues -gt 0){'Now'}
  elseif($count.BkTmc -gt 0){'Backup'}
  elseif(-not $curOk -or -not $bkOk -or $count.TmcUnread -gt 0){'NC'}
  else{'Conform'}
 if($state -eq 'Conform'){$off.Clear()}
 $seen=[Collections.Generic.HashSet[string]]::new()
 $off=[Collections.Generic.List[string]]@($off | Where-Object {$seen.Add($_)})
 return [pscustomobject]@{
  Project=$number;State=$state;Off=$off;Trusses=$trusses;TrussCount=$trusses.Count;HiddenNow=$hiddenNow
  BkCheckIn=[string]$bkCheckIn;CurCheckIn=[string]$curCheckIn
  BkArchive=$(if($bkSel.Archive){$bkSel.Archive.Name}else{$null});BkHow=$bkSel.How
  CurArchive=$(if($curSel.Archive){$curSel.Archive.Name}else{$null});CurHow=$curSel.How
  Archives=@($archives | ForEach-Object {$_.Name})
 }
}

# ----------------------------------------------------------------------------------------------
# HTML
# ----------------------------------------------------------------------------------------------
$Css=@'
body{font:14px/1.4 Segoe UI,Arial,sans-serif;margin:0;background:#f4f6f8;color:#1b2733}
header{background:#12304a;color:#fff;padding:14px 24px}header h1{margin:0;font-size:20px}header small{opacity:.8}header a{color:#9cd0ff}
main{padding:16px 24px}a{color:#0b5cad}
.badge{display:inline-block;padding:2px 9px;border-radius:11px;font-size:12px;font-weight:600;white-space:nowrap}
.b-ok{background:#d6f1de;color:#0d5c28}.b-bad{background:#fbd9d6;color:#9b1c12}.b-na{background:#e3e6ea;color:#4a5560}
.tabs{display:flex;gap:10px;margin-bottom:14px;flex-wrap:wrap}.tab{cursor:pointer;border-radius:6px;padding:10px 16px;min-width:150px;box-shadow:0 1px 2px #0002;border:2px solid transparent}.tab b{font-size:24px;display:block}.tab.on{border-color:#12304a}
.controls{margin:10px 0;display:flex;gap:16px;align-items:center;flex-wrap:wrap}
input[type=text],select{padding:5px 8px;border:1px solid #b8c2cc;border-radius:4px}input[type=text]{width:240px}
table{border-collapse:collapse;background:#fff;width:100%;box-shadow:0 1px 2px #0002}th,td{padding:5px 8px;border-bottom:1px solid #e3e8ed;text-align:left;vertical-align:top}
th{background:#eef1f4;position:sticky;top:0;font-size:12px}th.grp{text-align:center;background:#dde3e9;font-size:13px}td.n,th.n{text-align:right}
td.sep,th.sep{border-left:3px solid #c3ccd5}
.c-ok{background:#d6f1de;color:#0d5c28}.c-bad{background:#f4b9b3;color:#8a160c}.c-warn{background:#fdebc8;color:#7a4b00}.c-na{background:#f3f3f3;color:#888}.c-info{background:#dcebfa;color:#0b4a8a}
.tmc{font-family:Consolas,monospace}.tmc .f{display:none}.full .tmc .f{display:inline}.full .tmc .s{display:none}
.note{background:#fff8e1;border-left:4px solid #e0a800;padding:8px 12px;margin:8px 0}.note.bad{background:#fdecea;border-left-color:#c62828}
.info td{border:none;padding:2px 12px 2px 0}.info{box-shadow:none;background:none;width:auto;margin-bottom:10px}
.small{font-size:12px;color:#5a6672}.dim{color:#8a949e}
footer{margin-top:24px;padding:12px 16px;border-top:1px solid #c9d2db;color:#4a5560;font-size:12px}footer dt{font-weight:600;margin-top:6px}footer dd{margin:0 0 0 16px}
'@

function StateBadge([string]$s){'<span class="badge b-'+$States[$s][1]+'">'+(Esc $States[$s][0])+'</span>'}
function Css-For([string]$state,[string]$side){
 switch($state){
  'match'{'c-ok'} 'shown'{'c-ok'} 'differ'{'c-bad'} 'hidden'{'c-warn'} 'changed'{'c-info'} 'active'{'c-info'}
  'no file'{if($side -eq 'current'){'c-bad'}else{'c-warn'}}
  'no db'{if($side -eq 'current'){'c-bad'}else{'c-warn'}}
  default{'c-na'}
 }
}
function Tmc-Html($v){
 if(-not $v){return '<span class="dim">-</span>'}
 $short=$v.Substring(0,[Math]::Min(4,$v.Length))
 return '<span class="tmc" title="'+(Esc $v)+'"><span class="s">'+(Esc $short)+'</span><span class="f">'+(Esc $v)+'</span></span>'
}
function Eng-Html($row){
 if($null -eq $row){return '-'}
 $parts=@()
 if($row.Tid){$parts+='TID '+$row.Tid}
 if($row.Seq){$parts+='seq '+$row.Seq}
 if($row.SentAt){$parts+='sent '+$row.SentAt}
 if(-not $parts.Count){return 'none'}
 return (Esc ($parts -join ', '))
}
function Footer-Html{
 $items=foreach($k in $States.Keys){'<dt>'+(StateBadge $k)+'</dt><dd>'+(Esc $States[$k][2])+'</dd>'}
 '<footer><h3 style="margin:0">How to read this report</h3>'+
 '<dl>'+($items -join '')+'</dl>'+
 '<p><b>DB TMC</b> = ComponentTruss.TrussMatchCode. <b>Sent TMC</b> = Component.SentToEngineeringTrussMatchCode, recorded when the truss was sent and sealed. <b>File TMC</b> = the '+(Esc $TmcXmlName)+' value inside Trusses/&lt;name&gt;.tdlTruss, the file Job Processor sends. <b>File checksum</b> = MD5 of the .tdlTruss against ComponentHeader.TrussFileCheckSum (the check that starts Refresh Trusses). <b>Hidden now</b> = trusses with engineering data whose sent TMC differs from the DB TMC in the current database, so Director hides their engineering; it does not affect the state.</p>'+
 '<p><b>Archives:</b> backup = the .csdproj whose timestamp equals the backup Project.FilesCheckInId; current = the one that equals the current FilesCheckInId. Without an exact match the project is not comparable (the latest archive is still shown on the project page). Trusses below '+(Esc $LegacyCutoffVersion)+' are not expected to have a .tdlTruss.</p>'+
 '<p><b>Colours on project pages:</b> <span class="c-ok" style="padding:0 6px">green</span> agrees, or engineering shown &middot; <span class="c-bad" style="padding:0 6px">red</span> differs &middot; <span class="c-warn" style="padding:0 6px">amber</span> engineering hidden (sent TMC &ne; DB TMC) &middot; <span class="c-info" style="padding:0 6px">blue</span> changed since the backup, or restored by the script &middot; <span class="c-na" style="padding:0 6px">grey</span> not available. The File TMC cell is coloured by File TMC vs DB TMC on the same side. TMCs show 4 characters; tick "Full TMC" or hover for the whole code. Codes are compared case-insensitively.</p></footer>'
}

function Write-ProjectPage($o,[string]$path,[string]$runInfo){
 $sb=[Text.StringBuilder]::new()
 [void]$sb.Append('<!DOCTYPE html><html><head><meta charset="utf-8"><title>'+(Esc $o.Project)+' - TMC check</title><style>'+$Css+'</style></head><body>')
 [void]$sb.Append('<header><h1><a href="../index.html">All projects</a> / '+(Esc $o.Project)+' '+(StateBadge $o.State)+'</h1><small>'+(Esc $runInfo)+'</small></header><main>')
 if($o.Off.Count){[void]$sb.Append('<div class="note'+$(if($States[$o.State][1] -eq 'bad'){' bad'}else{''})+'"><b>What''s off:</b> '+(Esc ($o.Off -join '; '))+'</div>')}
 $ci={param($v)if($v){$v}else{'unknown'}}
 [void]$sb.Append('<table class="info"><tr><td><b>Backup</b></td><td>check-in '+(Esc (& $ci $o.BkCheckIn))+'</td><td>archive '+(Esc $(if($o.BkArchive){$o.BkArchive}else{'none'}))+'</td><td class="small">'+(Esc $o.BkHow)+'</td></tr>')
 [void]$sb.Append('<tr><td><b>Current</b></td><td>check-in '+(Esc (& $ci $o.CurCheckIn))+'</td><td>archive '+(Esc $(if($o.CurArchive){$o.CurArchive}else{'none'}))+'</td><td class="small">'+(Esc $o.CurHow)+'</td></tr>')
 [void]$sb.Append('<tr><td><b>Archives in folder</b></td><td colspan="3" class="small">'+(Esc $(if($o.Archives.Count){$o.Archives -join ', '}else{'none'}))+'</td></tr></table>')
 $nProb=@($o.Trusses | Where-Object {$_.Issues.Count -gt 0}).Count
 $nHid=$o.HiddenNow
 $nChg=@($o.Trusses | Where-Object {$_.TmcChange -eq 'changed'}).Count
 $nRes=@($o.Trusses | Where-Object {$_.LogState -eq 'active'}).Count
 [void]$sb.Append('<div class="controls"><input type="text" id="q" placeholder="Filter trusses"><select id="pf">')
 [void]$sb.Append('<option value="">All trusses ('+$o.TrussCount+')</option><option value="problem">Problems only ('+$nProb+')</option><option value="hidden">Engineering hidden now ('+$nHid+')</option><option value="changed">TMC changed since backup ('+$nChg+')</option><option value="restored">Restored by script ('+$nRes+')</option>')
 [void]$sb.Append('</select><label><input type="checkbox" id="full"> Full TMC</label><span class="small" id="shown"></span></div>')
 [void]$sb.Append('<table id="t"><thead><tr><th rowspan="2">Truss</th><th rowspan="2">Issues</th><th class="grp sep" colspan="5">Backup (before refresh)</th><th class="grp sep" colspan="5">Current</th><th class="sep" rowspan="2">DB TMC backup &rarr; now</th><th rowspan="2">Restore log</th><th rowspan="2">Notes</th></tr>')
 [void]$sb.Append('<tr><th class="sep">File TMC</th><th>DB TMC</th><th>Sent TMC</th><th>Engineering</th><th>File checksum</th><th class="sep">File TMC</th><th>DB TMC</th><th>Sent TMC</th><th>Engineering</th><th>File checksum</th></tr></thead><tbody>')
 foreach($t in $o.Trusses){
  $bkFile=$null;if($t.BkFile){$bkFile=$t.BkFile.Tmc}
  $curFile=$null;if($t.CurFile){$curFile=$t.CurFile.Tmc}
  $bkDb=$null;$bkSent=$null;if($t.BkRow){$bkDb=$t.BkRow.Tmc;$bkSent=$t.BkRow.Sent}
  $curDb=$null;$curSent=$null;if($t.CurRow){$curDb=$t.CurRow.Tmc;$curSent=$t.CurRow.Sent}
  $flags=' '
  if($t.Issues.Count){$flags+='problem '}
  if($t.CurEng -eq 'hidden'){$flags+='hidden '}
  if($t.TmcChange -eq 'changed'){$flags+='changed '}
  if($t.LogState -eq 'active'){$flags+='restored '}
  $issueHtml=if($t.Issues.Count){'<td class="c-bad">'+(Esc ((@($t.Issues | ForEach-Object {$IssueText[$_][1]})) -join '; '))+'</td>'}else{'<td class="dim">-</td>'}
  [void]$sb.Append('<tr data-f="'+$flags+'" data-n="'+(Esc $t.Name.ToLowerInvariant())+'"><td><b>'+(Esc $t.Name)+'</b></td>'+$issueHtml)
  [void]$sb.Append('<td class="sep '+(Css-For $t.BkFileTmc 'backup')+'" title="file vs DB: '+(Esc $StateText[$t.BkFileTmc])+'">'+(Tmc-Html $bkFile)+'</td>')
  [void]$sb.Append('<td>'+(Tmc-Html $bkDb)+'</td>')
  [void]$sb.Append('<td class="'+(Css-For $t.BkEng 'backup')+'">'+(Tmc-Html $bkSent)+'</td>')
  [void]$sb.Append('<td class="'+(Css-For $t.BkEng 'backup')+'">'+(Eng-Html $t.BkRow)+'</td>')
  [void]$sb.Append('<td class="'+(Css-For $t.BkFileSum 'backup')+'">'+(Esc $StateText[$t.BkFileSum])+'</td>')
  [void]$sb.Append('<td class="sep '+(Css-For $t.CurFileTmc 'current')+'" title="file vs DB: '+(Esc $StateText[$t.CurFileTmc])+'">'+(Tmc-Html $curFile)+'</td>')
  [void]$sb.Append('<td class="'+$(if($t.TmcChange -eq 'changed'){'c-info'}else{''})+'">'+(Tmc-Html $curDb)+'</td>')
  [void]$sb.Append('<td class="'+(Css-For $t.CurEng 'current')+'">'+(Tmc-Html $curSent)+'</td>')
  [void]$sb.Append('<td class="'+(Css-For $t.CurEng 'current')+'">'+(Eng-Html $t.CurRow)+'</td>')
  [void]$sb.Append('<td class="'+(Css-For $t.CurFileSum 'current')+'">'+(Esc $StateText[$t.CurFileSum])+'</td>')
  [void]$sb.Append('<td class="sep '+$(if($t.TmcChange -eq 'changed'){'c-info'}else{''})+'">'+(Esc $StateText[$t.TmcChange])+'</td>')
  [void]$sb.Append('<td class="'+(Css-For $t.LogState 'current')+'">'+(Esc $t.LogText)+'</td>')
  [void]$sb.Append('<td class="small">'+(Esc ($t.Notes -join '; '))+'</td></tr>')
 }
 [void]$sb.Append('</tbody></table>'+(Footer-Html)+'</main>')
 [void]$sb.Append(@'
<script>
var q=document.getElementById('q'),pf=document.getElementById('pf'),full=document.getElementById('full'),rows=document.querySelectorAll('#t tbody tr');
function draw(){var s=q.value.toLowerCase(),p=pf.value,n=0;for(var i=0;i<rows.length;i++){var r=rows[i],ok=(!p||r.getAttribute('data-f').indexOf(' '+p+' ')>=0)&&(!s||r.getAttribute('data-n').indexOf(s)>=0);r.style.display=ok?'':'none';if(ok)n++}document.getElementById('shown').textContent=n+' of '+rows.length+' trusses'}
q.oninput=draw;pf.onchange=draw;full.onchange=function(){document.body.className=full.checked?'full':''};
draw();
</script></body></html>
'@)
 WriteText $path $sb.ToString()
}

function Write-IndexPage($results,[string]$path,[string]$runInfo,$bannerHtml){
 $counts=[ordered]@{};foreach($k in $States.Keys){$counts[$k]=0};foreach($o in $results){$counts[$o.State]++}
 $order=@{};$i=0;foreach($k in $States.Keys){$order[$k]=$i;$i++}
 $sb=[Text.StringBuilder]::new()
 [void]$sb.Append('<!DOCTYPE html><html><head><meta charset="utf-8"><title>TMC check</title><style>'+$Css+'</style></head><body>')
 [void]$sb.Append('<header><h1>CSDirector TMC check (DIR-7201)</h1><small>'+(Esc $runInfo)+' | '+$results.Count+' projects</small></header><main>')
 [void]$sb.Append($bannerHtml)
 [void]$sb.Append('<div class="tabs">')
 foreach($k in $States.Keys){[void]$sb.Append('<div class="tab c-'+$States[$k][1]+'" data-s="'+$k+'"><b>'+$counts[$k]+'</b>'+(Esc $States[$k][0])+'</div>')}
 [void]$sb.Append('</div><div class="controls"><input type="text" id="q" placeholder="Filter projects"><label><input type="checkbox" id="bad"> Only projects that don''t conform</label><span class="small">Click a card to show only that state.</span><span class="small" id="shown"></span></div>')
 [void]$sb.Append('<table id="t"><thead><tr><th>Project</th><th>State</th><th>What''s off</th><th class="n">Trusses</th><th class="n">Hidden now</th></tr></thead><tbody>')
 foreach($o in @($results | Sort-Object @{Expression={$order[$_.State]}},@{Expression={$_.Project}})){
  $off=if($o.Off.Count){Esc ($o.Off -join '; ')}else{'<span class="dim">-</span>'}
  $hid=if($o.HiddenNow -gt 0){[string]$o.HiddenNow}else{'<span class="dim">0</span>'}
  [void]$sb.Append('<tr data-s="'+$o.State+'" data-n="'+(Esc (([string]$o.Project).ToLowerInvariant()))+'"><td><a href="projects/'+(SafeName $o.Project)+'.html"><b>'+(Esc $o.Project)+'</b></a></td><td>'+(StateBadge $o.State)+'</td><td>'+$off+'</td><td class="n">'+$o.TrussCount+'</td><td class="n">'+$hid+'</td></tr>')
 }
 [void]$sb.Append('</tbody></table>'+(Footer-Html)+'</main>')
 [void]$sb.Append(@'
<script>
var q=document.getElementById('q'),bad=document.getElementById('bad'),rows=document.querySelectorAll('#t tbody tr'),st='';
function draw(){var s=q.value.toLowerCase(),n=0;for(var i=0;i<rows.length;i++){var r=rows[i],v=r.getAttribute('data-s'),ok=(!s||r.getAttribute('data-n').indexOf(s)>=0)&&(!bad.checked||v!=='Conform')&&(!st||v===st);r.style.display=ok?'':'none';if(ok)n++}document.getElementById('shown').textContent=n+' of '+rows.length+' projects';
var cs=document.querySelectorAll('.tab');for(var j=0;j<cs.length;j++){cs[j].className=cs[j].className.replace(' on','')+(cs[j].getAttribute('data-s')===st?' on':'')}}
q.oninput=draw;bad.onchange=draw;
var cs=document.querySelectorAll('.tab');for(var j=0;j<cs.length;j++){cs[j].onclick=function(){var p=this.getAttribute('data-s');st=(st===p?'':p);draw()}}
draw();
</script></body></html>
'@)
 WriteText $path $sb.ToString()
}

$CsvHeader=@('Project','Project_State','Truss','Issues','Backup_Archive','Backup_FileTmc','Backup_DbTmc','Backup_SentTmc','Backup_TID','Backup_Seq','Backup_SentAt','Backup_Engineering','Backup_FileVsDb','Backup_FileChecksum','Current_Archive','Current_FileTmc','Current_DbTmc','Current_SentTmc','Current_TID','Current_Seq','Current_SentAt','Current_Engineering','Current_FileVsDb','Current_FileChecksum','DbTmc_BackupToNow','RestoreLog','Notes')
function CsvRows($o){
 foreach($t in $o.Trusses){
  $b=$t.BkRow;$c=$t.CurRow
  CsvLine @($o.Project,$States[$o.State][0],$t.Name,((@($t.Issues | ForEach-Object {$IssueText[$_][1]})) -join '; '),$o.BkArchive,
   $(if($t.BkFile){$t.BkFile.Tmc}),$(if($b){$b.Tmc}),$(if($b){$b.Sent}),$(if($b){$b.Tid}),$(if($b){$b.Seq}),$(if($b){$b.SentAt}),$t.BkEng,$t.BkFileTmc,$t.BkFileSum,
   $o.CurArchive,$(if($t.CurFile){$t.CurFile.Tmc}),$(if($c){$c.Tmc}),$(if($c){$c.Sent}),$(if($c){$c.Tid}),$(if($c){$c.Seq}),$(if($c){$c.SentAt}),$t.CurEng,$t.CurFileTmc,$t.CurFileSum,
   $t.TmcChange,$t.LogText,($t.Notes -join '; '))
 }
}

# ----------------------------------------------------------------------------------------------
# SQL (read only)
# ----------------------------------------------------------------------------------------------
function Q($sql,$params){
 $cmd=$script:Conn.CreateCommand();$cmd.CommandText=$sql;$cmd.CommandTimeout=600
 if($params){foreach($k in $params.Keys){[void]$cmd.Parameters.AddWithValue('@'+$k,$params[$k])}}
 $dt=[Data.DataTable]::new();$ad=[Data.SqlClient.SqlDataAdapter]::new($cmd)
 try{[void]$ad.Fill($dt)}finally{$ad.Dispose();$cmd.Dispose()}
 return ,$dt
}
function DbPrefix([string]$name){if(-not $name){return ''};return '['+$name.Replace(']',']]')+'].'}

function Get-CheckIns([string]$prefix,[bool]$hasCol,$params,[string]$filter){
 $col=if($hasCol){'p.FilesCheckInId'}else{'CAST(NULL AS nvarchar(50))'}
 $dt=Q ('SELECT p.ProjectNumber,'+$col+' AS FilesCheckInId FROM '+$prefix+'dbo.Project p WHERE p.ProjectNumber IN ('+$filter+')') $params
 $d=[Collections.Generic.Dictionary[string,object]]::new([StringComparer]::OrdinalIgnoreCase)
 foreach($r in $dt.Rows){$d[[string]$r['ProjectNumber']]=$(if(IsNull $r['FilesCheckInId']){$null}else{[string]$r['FilesCheckInId']})}
 return ,$d
}
function Get-TrussRows([string]$prefix,$params,[string]$filter){
 $sql='SELECT p.ProjectNumber,h.ComponentHeaderKey,h.Name,h.TrussFileCheckSum,t.TrussMatchCode,t.AnalysisVersion,c.SentToEngineeringTrussMatchCode,c.RemoteTransactionID,c.EngineeringSequenceNumber,c.SentToEngineeringDateTime'+
  ' FROM '+$prefix+'dbo.Project p JOIN '+$prefix+'dbo.ComponentHeader h ON h.ProjectEventKey=p.EventKey'+
  ' LEFT JOIN '+$prefix+'dbo.Component c ON c.ComponentKey=h.ComponentHeaderKey'+
  ' LEFT JOIN '+$prefix+'dbo.ComponentTruss t ON t.ComponentKey=h.ComponentHeaderKey'+
  ' WHERE p.ProjectNumber IN ('+$filter+') ORDER BY p.ProjectNumber,h.Name'
 $dt=Q $sql $params
 $d=[Collections.Generic.Dictionary[string,object]]::new([StringComparer]::OrdinalIgnoreCase)
 foreach($r in $dt.Rows){$n=[string]$r['ProjectNumber'];if(-not $d.ContainsKey($n)){$d[$n]=[Collections.Generic.List[object]]::new()};$d[$n].Add((New-DbRow $r))}
 return ,$d
}
# Latest Restore-HiddenEngineering log row per truss, from every dbo.EngRestoreLog_* table.
function Get-RestoreLog{
 $d=[Collections.Generic.Dictionary[string,object]]::new([StringComparer]::OrdinalIgnoreCase)
 $tables=Q "SELECT name FROM sys.tables WHERE name LIKE N'EngRestoreLog[_]%' AND SCHEMA_NAME(schema_id)=N'dbo'" $null
 foreach($tr in $tables.Rows){
  $tn='[dbo].['+([string]$tr['name']).Replace(']',']]')+']'
  try{$dt=Q ('SELECT ComponentKey,OldSentTmc,NewSentTmc,RunAt,RolledBackAt FROM '+$tn) $null}
  catch{Write-Warning ('Could not read '+$tn+': '+$_.Exception.Message);continue}
  foreach($r in $dt.Rows){
   $k=[string]$r['ComponentKey'];$at=$r['RunAt']
   if($d.ContainsKey($k) -and -not (IsNull $at) -and $d[$k].RunAtRaw -ge [datetime]$at){continue}
   $d[$k]=[pscustomobject]@{OldSentTmc=NormTmc $r['OldSentTmc'];NewSentTmc=NormTmc $r['NewSentTmc'];RunAt=FormatDate $at;RunAtRaw=$(if(IsNull $at){[datetime]::MinValue}else{[datetime]$at});RolledBackAt=FormatDate $r['RolledBackAt']}
  }
 }
 return ,$d
}

# ----------------------------------------------------------------------------------------------
# Main
# ----------------------------------------------------------------------------------------------
function Invoke-Main{
 Write-Host ''
 Write-Host 'CSDirector: TMC check (DIR-7201)' -ForegroundColor Cyan
 Write-Host 'Checks that every .tdlTruss TMC agrees with the database, now and at the backup.'
 Write-Host ('Authentication: '+$(if($SqlUser){'SQL login ('+$SqlUser+')'}else{'Windows'})+'. Databases and archives are read only.')
 Write-Host 'Press Enter to accept each default shown in brackets. Command-line values skip their prompts.'
 Write-Host ''
 foreach($inputName in @('ProjectsRoot','Server','Database','BackupDatabase','ProjectId','OutputDirectory')){
  if($script:BoundParams.ContainsKey($inputName)){continue}
  $label=switch($inputName){
   'ProjectsRoot'{'Projects folder'}
   'Server'{'SQL server / instance'}
   'Database'{'Current database name'}
   'BackupDatabase'{'Backup database name (the copy from before the refresh)'}
   'ProjectId'{'Project numbers, comma separated'}
   'OutputDirectory'{'Output folder base (timestamp appended)'}
  }
  if($inputName -eq 'BackupDatabase'){
   do{$answer=Read-Host ($label)}while([string]::IsNullOrWhiteSpace($answer))
   $script:BackupDatabase=$answer.Trim();continue
  }
  if($inputName -eq 'ProjectId'){
   $answer=Read-Host ($label+' [all]')
   if(-not [string]::IsNullOrWhiteSpace($answer)){$script:ProjectId=@($answer -split '[,;\s]+' | Where-Object {$_})}
   continue
  }
  $default=Get-Variable -Name $inputName -Scope Script -ValueOnly
  $answer=Read-Host ($label+' ['+$default+']')
  if(-not [string]::IsNullOrWhiteSpace($answer)){Set-Variable -Name $inputName -Scope Script -Value $answer.Trim()}
 }
 if($ProjectId){$script:ProjectId=@($ProjectId | ForEach-Object {$_ -split '[,;\s]+'} | Where-Object {$_})}
 if($Server -ieq 'SST'){$script:Server='.\SST'}
 if(-not $BackupDatabase){throw 'The backup database name is required.'}
 $sameDb=($BackupDatabase -ieq $Database)
 if($sameDb){Write-Warning ("The backup and current database are both '"+$Database+"'. Both sides show the same database values, so 'Inconsistent at backup' and 'TMC changed since backup' are not meaningful in this run.")}

 $builder=[Data.SqlClient.SqlConnectionStringBuilder]::new()
 $builder['Data Source']=$Server;$builder['Initial Catalog']=$Database;$builder['Application Name']='csdirector-database-tmc-check';$builder['ApplicationIntent']='ReadOnly'
 if($SqlUser){
  if(-not $env:CSD_SQL_PASSWORD){throw 'Set the CSD_SQL_PASSWORD environment variable when using -SqlUser.'}
  $builder['Integrated Security']=$false;$builder['User ID']=$SqlUser;$builder['Password']=$env:CSD_SQL_PASSWORD
 }else{$builder['Integrated Security']=$true}
 $script:Conn=[Data.SqlClient.SqlConnection]::new($builder.ConnectionString)
 try{$script:Conn.Open()}catch{throw ("Could not connect to '"+$Server+"' / '"+$Database+"': "+$_.Exception.Message)}
 try{
  $chk=Q 'SELECT DB_ID(@b) AS Id' @{b=$BackupDatabase}
  if(IsNull $chk.Rows[0]['Id']){
   $dbs=Q "SELECT name FROM sys.databases WHERE database_id>4 ORDER BY name" $null
   throw ("Backup database '"+$BackupDatabase+"' was not found on '"+$Server+"'. Databases there: "+((@($dbs.Rows | ForEach-Object {$_['name']})) -join ', '))
  }
  $bkPrefix=DbPrefix $BackupDatabase
  $cols=Q ("SELECT (SELECT COUNT(*) FROM sys.columns WHERE object_id=OBJECT_ID(N'dbo.Project') AND name=N'FilesCheckInId') AS Cur, (SELECT COUNT(*) FROM "+$bkPrefix+"sys.columns WHERE object_id=OBJECT_ID(@bo) AND name=N'FilesCheckInId') AS Bk") @{bo=($bkPrefix+'dbo.Project')}
  $curHasCi=[int]$cols.Rows[0]['Cur'] -gt 0;$bkHasCi=[int]$cols.Rows[0]['Bk'] -gt 0
  if(-not $curHasCi){Write-Warning 'The current database has no Project.FilesCheckInId, so no archive can be matched to it.'}
  if(-not $bkHasCi){Write-Warning 'The backup database has no Project.FilesCheckInId, so no archive can be matched to it.'}
  Write-Host 'Reading the restore log...'
  $log=Get-RestoreLog
  Write-Host ('Restore log rows (latest per truss): '+$log.Count)

  $work=[Collections.Generic.List[object]]::new()
  $hasRoot=$ProjectsRoot -and (Test-Path -LiteralPath $ProjectsRoot -PathType Container)
  if(-not $hasRoot){Write-Warning ("Projects folder '"+$ProjectsRoot+"' not found. No file values can be read.")}
  if($ProjectId){
   foreach($p in $ProjectId){$work.Add(@($p,$(if($hasRoot){Join-Path $ProjectsRoot $p}else{$null})))}
  }elseif($hasRoot){
   foreach($d in (Get-ChildItem -LiteralPath $ProjectsRoot -Directory | Sort-Object Name)){
    if($d.Name -ieq 'DeletedProjects'){continue}
    if(@(Get-ChildItem -LiteralPath $d.FullName -Filter '*.csdproj' -File | Where-Object {$_.Name -notmatch '^Attachments?_'}).Count -eq 0){continue}
    $work.Add(@($d.Name,$d.FullName))
   }
  }else{throw 'No projects folder and no -ProjectId: nothing to check.'}
  if($Limit -gt 0 -and $work.Count -gt $Limit){$work.RemoveRange($Limit,$work.Count-$Limit)}
  Write-Host ('Projects to check: '+$work.Count)

  $stamp=(Get-Date).ToString('yyyyMMdd-HHmmss',$Inv)
  $outDir=$OutputDirectory+'-'+$stamp
  $projDir=Join-Path $outDir 'projects'
  [void](New-Item -ItemType Directory -Force -Path $projDir)
  $runInfo='Server '+$Server+' | current '+$Database+' | backup '+$BackupDatabase+' | projects folder '+$ProjectsRoot+' | '+(Get-Date).ToString('yyyy-MM-dd HH:mm',$Inv)
  $csv=[IO.StreamWriter]::new((Join-Path $outDir 'all-trusses.csv'),$false,[Text.UTF8Encoding]::new($true))
  $csv.WriteLine((CsvLine $CsvHeader))
  $results=[Collections.Generic.List[object]]::new()
  $done=0
  try{
   for($start=0;$start -lt $work.Count;$start+=50){
    $batch=[Collections.Generic.List[object]]::new()
    for($i=$start;$i -le [Math]::Min($start+49,$work.Count-1);$i++){$batch.Add($work[$i])}
    $params=@{};$ph=for($i=0;$i -lt $batch.Count;$i++){$params['p'+$i]=[string]$batch[$i][0];'@p'+$i}
    $filter=$ph -join ','
    Write-Progress -Activity 'TMC check' -Status ('Reading databases for projects '+($start+1)+'-'+($start+$batch.Count)+' of '+$work.Count) -PercentComplete ([int](100*$done/[Math]::Max(1,$work.Count)))
    $curCi=Get-CheckIns '' $curHasCi $params $filter
    $bkCi=Get-CheckIns $bkPrefix $bkHasCi $params $filter
    $curT=Get-TrussRows '' $params $filter
    $bkT=Get-TrussRows $bkPrefix $params $filter
    foreach($w in $batch){
     $number=[string]$w[0]
     Write-Progress -Activity 'TMC check' -Status ('Project '+$number+' ('+($done+1)+' of '+$work.Count+')') -PercentComplete ([int](100*$done/[Math]::Max(1,$work.Count)))
     $archives=Get-ProjectArchives $w[1]
     $cr=@();if($curT.ContainsKey($number)){$cr=$curT[$number]}
     $br=@();if($bkT.ContainsKey($number)){$br=$bkT[$number]}
     $ccheck=$null;if($curCi.ContainsKey($number)){$ccheck=$curCi[$number]}
     $bcheck=$null;if($bkCi.ContainsKey($number)){$bcheck=$bkCi[$number]}
     $o=Invoke-ProjectAnalysis $number $cr $br $ccheck $bcheck $curCi.ContainsKey($number) $bkCi.ContainsKey($number) $archives $log $TmcXmlName
     Write-ProjectPage $o (Join-Path $projDir ((SafeName $number)+'.html')) $runInfo
     foreach($line in (CsvRows $o)){$csv.WriteLine($line)}
     $o.Trusses=$null   # the index only needs the counts
     $results.Add($o)
     $done++
    }
   }
  }finally{$csv.Dispose();Write-Progress -Activity 'TMC check' -Completed}

  $banner=''
  if($sameDb){$banner+='<div class="note"><b>Backup and current are the same database ('+(Esc $Database)+').</b> Both sides show the same database values, so "Inconsistent at backup" and "TMC changed since backup" are not meaningful in this run. The file-vs-database check against the current archive still is.</div>'}
  if($script:Stats.FilesRead -gt 0 -and $script:Stats.TmcFound -eq 0){
   $hint=if($script:NameHints.Count){' XML names containing "match" in the first files: '+(Esc ((@($script:NameHints) | Sort-Object) -join ', '))+'. Run again with -TmcXmlName &lt;name&gt;.'}else{' No XML names containing "match" were found.'}
   $banner+='<div class="note bad"><b>No TMC was found in any .tdlTruss under the name "'+(Esc $TmcXmlName)+'".</b> No file TMC could be compared, so no project can conform.'+$hint+'</div>'
  }elseif($script:Stats.TmcMissing -gt 0){$banner+='<div class="note">'+$script:Stats.TmcMissing+' of '+$script:Stats.FilesRead+' .tdlTruss files have no "'+(Esc $TmcXmlName)+'" value.</div>'}
  if($script:Stats.XmlErrors -gt 0){$banner+='<div class="note">'+$script:Stats.XmlErrors+' .tdlTruss files could not be read as XML.</div>'}
  Write-IndexPage $results (Join-Path $outDir 'index.html') $runInfo $banner
 }finally{$script:Conn.Dispose()}

 Write-Host ''
 Write-Host 'Done.' -ForegroundColor Green
 foreach($k in $States.Keys){$n=@($results | Where-Object {$_.State -eq $k}).Count;Write-Host ('  {0,-24} {1}' -f $States[$k][0],$n)}
 Write-Host ('  .tdlTruss files read: '+$script:Stats.FilesRead+', TMC found in '+$script:Stats.TmcFound)
 if($script:Stats.FilesRead -gt 0 -and $script:Stats.TmcFound -eq 0){
  Write-Warning ("No TMC found under the XML name '"+$TmcXmlName+"'. Names containing 'match': "+$(if($script:NameHints.Count){(@($script:NameHints) | Sort-Object) -join ', '}else{'none'})+'. Use -TmcXmlName.')
 }
 $index=Join-Path $outDir 'index.html'
 Write-Host ('Report: '+$index)
 Write-Host ('Open it: '+([Uri]([IO.Path]::GetFullPath($index))).AbsoluteUri)
}

$script:BoundParams=$PSBoundParameters
if($MyInvocation.InvocationName -ne '.'){Invoke-Main}
