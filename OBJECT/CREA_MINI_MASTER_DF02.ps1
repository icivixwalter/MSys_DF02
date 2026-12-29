# Costruisce il mini master nel proprietario e ne manda una copia al gestore
param([string]$Prop,[string]$Ge,[string]$Mod,[string]$Foto='',[string]$Parte='P')
$ErrorActionPreference='Stop'; $q='MSY_DF02_T01SEL_G0'; $M='MSY_DF02_T01FRM_M01_TIPI_OGGETTO'; $S1='MSY_DF02_T01FRM_S01_TIPI'; $S2='MSY_DF02_T01FRM_S02_OGGETTI'; $md='MSY_DF02_T01MDL_G01_OGGETTI'
function cm($x){[int]($x*567)}
$sql=[ordered]@{
 "${q}1_OGGETTI"="SELECT Switch([Type]=1,'TABLE',[Type]=4 Or [Type]=6,'TABLES_LINK',[Type]=5,'QUERY',[Type]=-32768,'FORMS',[Type]=-32764,'REPORTS',[Type]=-32766,'MACRO',[Type]=-32761,'MODULES',[Type]=-32756,'PAGES') AS TIPO, [Name] AS OGGETTO, [DateUpdate] AS MODIFICATO, [Database] AS COLLEGATA_A FROM MSysObjects WHERE [Type] In (1,4,5,6,-32768,-32764,-32766,-32761,-32756) And [Name] Not Like '~*' And [Name] Not Like 'MSys[A-Z]*';"
 "${q}2_TIPI"="SELECT TIPO_OGGETTO_s AS TIPO, NOTE_TIPO_OGGETTO_s AS NOTE_TIPO, IIf([TIPO_OGGETTO_s]='TUTTI',DCount('*','${q}1_OGGETTI'),DCount('*','${q}1_OGGETTI','TIPO=''' & [TIPO_OGGETTO_s] & '''')) AS QUANTI FROM MSys_DF02_TIPO_OGGETTO ORDER BY IIf([TIPO_OGGETTO_s]='TUTTI',0,1), TIPO_OGGETTO_s;"
 "${q}3_SCELTI"="SELECT * FROM ${q}1_OGGETTI WHERE DF02_Tipo()='TUTTI' Or TIPO=DF02_Tipo() ORDER BY TIPO, OGGETTO;" }
$desc=@{ "${q}1_OGGETTI"='Oggetti del database aperto con il tipo di DF02.'; "${q}2_TIPI"='Tipi di oggetto di DF02 con il numero di oggetti del database.'; "${q}3_SCELTI"='Oggetti del tipo scelto nel mini master DF02.' }
$tmp=Join-Path $env:TEMP 'DF02_BUILD'; New-Item -ItemType Directory -Force $tmp | Out-Null
$acc=$null
# una sessione di Access per ogni maschera: la seconda CreateForm nella stessa sessione si blocca
function Chiudi{ if($script:acc){ try{$script:acc.CloseCurrentDatabase()}catch{}; try{$script:acc.Quit(2)}catch{}; [void][Runtime.InteropServices.Marshal]::ReleaseComObject($script:acc); $script:acc=$null; [GC]::Collect(); Start-Sleep -Milliseconds 800 } }
function Libero($p){ for($i=0;$i -lt 40;$i++){ try{ $h=[IO.File]::Open($p,'Open','ReadWrite','None'); $h.Close(); return }catch{ Start-Sleep -Milliseconds 500 } }; throw "file occupato: $p" }
function Apri($p){ Chiudi; [GC]::WaitForPendingFinalizers(); Libero $p; $script:acc=New-Object -ComObject Access.Application; $script:acc.Visible=$true; $script:acc.AutomationSecurity=1; $script:acc.OpenCurrentDatabase($p,$true) }
function Descrivi($cont,$n,$t){ $o=$acc.CurrentDb().Containers.Item($cont).Documents.Item($n); try{$o.Properties.Item('Description').Value=$t}catch{ $o.Properties.Append($o.CreateProperty('Description',10,$t)) } }
try {
 if($Parte -eq 'P'){
 Apri $Prop
 $db=$acc.CurrentDb(); $nomi=@($db.QueryDefs|ForEach-Object Name)+@($db.Containers.Item('Forms').Documents|ForEach-Object Name)+@($db.Containers.Item('Modules').Documents|ForEach-Object Name)
 $gia=@(@($sql.Keys)+$M,$S1,$S2,$md | Where-Object {$nomi -contains $_}); if($gia){ throw "gia' presenti nel proprietario: $($gia -join ', ')" }
 $acc.LoadFromText(5,$md,$Mod)
 foreach($k in $sql.Keys){ [void]$db.CreateQueryDef($k,$sql[$k]); $db.QueryDefs.Refresh(); $db.Containers.Item('Tables').Documents.Refresh(); Descrivi 'Tables' $k $desc[$k] }
 $b=Join-Path (Split-Path $Mod) 'MSY_DF02_T01MDL_G02_COSTRUZIONE.bas'; $acc.LoadFromText(5,'DF02_TMP_BUILD',$b); $x=$acc.Run('DF02_Build'); "costruzione: $x"; $acc.DoCmd.DeleteObject(5,'DF02_TMP_BUILD'); if($x -ne 'OK'){ throw $x }
 Descrivi 'Forms' $M 'Mini master DF02: tipi di oggetto Access e oggetti del database aperto.'; Descrivi 'Forms' $S1 'Elenco dei tipi, figlio del mini master DF02.'; Descrivi 'Forms' $S2 'Oggetti del tipo scelto, figlio del mini master DF02.'; Descrivi 'Modules' $md 'Funzioni del mini master DF02.'
 'proprietario: mini master creato'


 }else{
 Apri $Ge; $db=$acc.CurrentDb(); $nomi=@($db.QueryDefs|ForEach-Object Name)+@($db.Containers.Item('Forms').Documents|ForEach-Object Name)
 $gia=@(@($sql.Keys)+$M,$S1,$S2 | Where-Object {$nomi -contains $_}); if($gia){ throw "gia' presenti nel gestore: $($gia -join ', ')" }
 foreach($t in @($db.TableDefs | Where-Object { $_.Name -like 'MSys_DF02_*' -and $_.Connect })){ if($t.Connect -ne ";DATABASE=$Prop"){ $t.Connect=";DATABASE=$Prop"; $t.RefreshLink(); "gestore: $($t.Name.Substring(0,[math]::Min(24,$t.Name.Length))) collegata al proprietario" } }
 $acc.LoadFromText(5,$md,$Mod); foreach($k in $sql.Keys){ [void]$db.CreateQueryDef($k,$sql[$k]); $db.QueryDefs.Refresh(); $db.Containers.Item('Tables').Documents.Refresh(); Descrivi 'Tables' $k $desc[$k] }
 $b=Join-Path (Split-Path $Mod) 'MSY_DF02_T01MDL_G02_COSTRUZIONE.bas'; $acc.LoadFromText(5,'DF02_TMP_BUILD',$b); $x=$acc.Run('DF02_Build'); "costruzione: $x"; $acc.DoCmd.DeleteObject(5,'DF02_TMP_BUILD'); if($x -ne 'OK'){ throw $x }
 Descrivi 'Forms' $M 'Copia dal proprietario MSys_DF02.mdb: si corregge li''.'; 'gestore: mini master ricevuto'
 # prova: ogni tipo mostra i suoi oggetti e il numero e' quello dichiarato
 $acc.DoCmd.OpenForm($M); $fm=$acc.Forms.Item($M); $st=$fm.Controls.Item('sfTipi').Form; $so=$fm.Controls.Item('sfOggetti').Form; $rs=$st.Recordset; $rs.MoveFirst(); $ko=0
 while(-not $rs.EOF){ $t=$rs.Fields.Item('TIPO').Value; $w=$rs.Fields.Item('QUANTI').Value; [void]$acc.Run('DF02_TipoScelto'); $c=$so.RecordsetClone; if(-not $c.EOF){$c.MoveLast()}; $ok=($c.RecordCount -eq $w -and $acc.Run('DF02_Tipo') -eq $t); if(-not $ok){$ko++}; "  $(if($ok){'OK'}else{'KO'}) ${t}: $w (mostrati $($c.RecordCount))"; $rs.MoveNext() }
 $rs.MoveFirst(); [void]$acc.Run('DF02_TipoScelto'); "prove fallite: $ko"
 if($Foto){ $acc.DoCmd.RunCommand(10); $acc.DoCmd.Maximize(); Start-Sleep 2; Add-Type -AssemblyName System.Drawing; Add-Type 'using System; using System.Runtime.InteropServices; public static class Fin { [DllImport("user32.dll")] public static extern bool PrintWindow(IntPtr h, IntPtr dc, uint f); [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out R r); [DllImport("user32.dll")] public static extern bool SetProcessDPIAware(); public struct R { public int L, T, Ri, B; } }'
  [void][Fin]::SetProcessDPIAware(); $h=[IntPtr]$acc.hWndAccessApp(); $z=New-Object Fin+R; [void][Fin]::GetWindowRect($h,[ref]$z); $b=New-Object Drawing.Bitmap ($z.Ri-$z.L),($z.B-$z.T); $g=[Drawing.Graphics]::FromImage($b); $dc=$g.GetHdc(); [void][Fin]::PrintWindow($h,$dc,2); $g.ReleaseHdc($dc); $b.Save($Foto) }
 $acc.DoCmd.Close(2,$M,2); "ESITO: $(if($ko){'KO'}else{'OK'})"
 }
} catch { "ERRORE riga $($_.InvocationInfo.ScriptLineNumber): $($_.Exception.Message)" } finally { Chiudi }
