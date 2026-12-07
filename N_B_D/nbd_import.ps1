# nbd_import.ps1 - перенос записей из программы «Поиск каталожных номеров» в базу Free_Db.accdb
# Запуск: двойной щелчок по «Перенос_в_базу.bat» (лежит рядом, в папке N_B_D).
# Что делает:
#   1. Находит самый свежий файл nbd_export_<дата>.json (в папке N_B_D или в «Загрузках»), который создает кнопка «Выгрузить для базы Access».
#   2. Показывает, что будет перенесено, и спрашивает подтверждение.
#   3. Делает резервную копию базы в «Data base of these loaders\Резервные копии».
#   4. Добавляет новые каталожные номера в Data_base_loaders_2024 (и в таблицу <модель>_Katalog, если она есть),
#      паспорта - в таблицу <модель>_Pasport (новая модель - в Data_base_Model_2024 и две новые таблицы).
#   5. Уже перенесенные записи не дублирует: при повторном запуске они обновляются (связь хранится в nbd_import_map.txt).
# Фото и PDF в базу не кладутся: в базе только имена файлов, сами файлы лежат в Files\TOYOTA\<модель>\<узел>_<номер>\.
param([string]$Root = '', [switch]$Relaunched, [switch]$Auto, [string]$Link = '')   # -Auto: запуск кнопкой из программы, без вопросов
$ErrorActionPreference = 'Stop'
if (-not $Root) { $Root = Split-Path -Parent $MyInvocation.MyCommand.Path }
$root    = $Root.TrimEnd('\')
$scriptFile = Join-Path $root 'nbd_import.ps1'
$dbDir   = Join-Path $root 'Data base of these loaders'
$db      = Join-Path $dbDir 'Free_Db.accdb'
$logFile = Join-Path $root 'nbd_import_log.txt'
$mapFile = Join-Path $root 'nbd_import_map.txt'

function Say([string]$s, [string]$c = 'Gray') { Write-Host $s -ForegroundColor $c; Add-Content -Path $logFile -Value $s -Encoding UTF8 }
function Finish([int]$code) { if ($cn -and $cn.State -eq 'Open') { $cn.Close() }; Write-Host ''; if ($Auto -and $code -eq 0) { Start-Sleep -Seconds 5; exit 0 }; Read-Host 'Нажмите Enter, чтобы закрыть окно' | Out-Null; exit $code }

Say ''
Say ('===== ' + (Get-Date -Format 'dd.MM.yyyy HH:mm:ss') + ' =====') 'White'
if (-not (Test-Path $db)) { Say "Не найдена база: $db" 'Red'; Finish 1 }

# ---------- 1. Файл выгрузки ----------
$dl = Join-Path $env:USERPROFILE 'Downloads'
function FindExports([string]$pat) {
  $c = @(); $c += Get-ChildItem -Path $root -Filter $pat -File -ErrorAction SilentlyContinue
  if (Test-Path $dl) { $c += Get-ChildItem -Path $dl -Filter $pat -File -ErrorAction SilentlyContinue }
  return @($c | Where-Object { $_ -and $_.Length -gt 0 })
}
$want = ''; if ($Link -match '(nbd_export_[0-9_-]+)') { $want = $Matches[1] }
if ($want) {   # запуск кнопкой: ждать именно тот файл, который программа только что выгрузила (браузер может сохранять его несколько секунд)
  Say "Жду файл выгрузки $want.json ..."
  $cands = @()
  for ($w = 0; $w -lt 120 -and $cands.Count -eq 0; $w++) { $cands = FindExports ($want + '*.json'); if ($cands.Count -eq 0) { Start-Sleep -Milliseconds 500 } }
  if ($cands.Count -eq 0) { Say "Файл $want.json не появился ни в папке N_B_D, ни в «Загрузках». Проверьте, куда браузер сохраняет файлы, и нажмите кнопку снова." 'Red'; Finish 1 }
  Start-Sleep -Milliseconds 500
} else { $cands = FindExports 'nbd_export*.json' }   # nbd_export_<дата>.json - берется самый свежий
if ($cands.Count -eq 0) { Say 'Не найден файл nbd_export_<дата>.json. В программе нажмите «Выгрузить для базы Access» и запустите скрипт снова.' 'Red'; Finish 1 }
$src = $cands | Sort-Object LastWriteTime -Descending | Select-Object -First 1
Say ("Файл выгрузки: " + $src.FullName + "  (" + $src.LastWriteTime.ToString('dd.MM.yyyy HH:mm') + ")")
$data = Get-Content -Path $src.FullName -Raw -Encoding UTF8 | ConvertFrom-Json
if ($data.format -ne 'nbd_export') { Say 'Это не файл выгрузки программы.' 'Red'; Finish 1 }
$catalog = @($data.catalog); $passports = @($data.passports); $mlist = @($data.models | Where-Object { $_ })
$trb = $data.terberg   # TERBERG: паспорта, удалённые паспорта и каталог (с версии программы 1.88)

# ---------- карта уже перенесенных записей ----------
$map = @{}
if (Test-Path $mapFile) { Get-Content $mapFile -Encoding UTF8 | ForEach-Object { $f = $_ -split "`t"; if ($f.Count -ge 2) { $map[$f[0]] = $f } } }
$newC = @($catalog | Where-Object { -not $map.ContainsKey('C' + $_.uid) }).Count
$newP = @($passports | Where-Object { -not $map.ContainsKey('P' + $_.uid) }).Count
Say ''
Say "Каталожных номеров в файле: $($catalog.Count) (новых: $newC, остальные будут обновлены)" 'Cyan'
Say "Паспортов в файле: $($passports.Count) (новых: $newP)" 'Cyan'
Say "Моделей в таблице паспортов: $($mlist.Count) (недостающие будут добавлены в Data_base_Model_2024)" 'Cyan'
if ($trb) { Say "TERBERG: паспортов $(@($trb.passports).Count), удалено в программе $(@($trb.removed).Count), позиций каталога $(@($trb.catalog).Count) (таблицы TERBERG_Pasport и TERBERG_Katalog)" 'Cyan' }

# проверка до подключения: сам скрипт при открытии базы тоже создает Free_Db.laccdb
$lock = [IO.Path]::ChangeExtension($db, '.laccdb')
if (Test-Path $lock) {   # старый файл блокировки (остался после прошлого запуска) удаляется сам; если удалить нельзя - база действительно открыта
  try { Remove-Item -Path $lock -Force -ErrorAction Stop; Say 'Удален старый файл блокировки Free_Db.laccdb.' }
  catch { Say 'Внимание: база Free_Db.accdb сейчас открыта в программе на Delphi или в Access. Закройте ее перед переносом.' 'Yellow' } }
# ---------- 2. Подключение к базе ----------
Add-Type -AssemblyName System.Data
$cn = $null
foreach ($prov in 'Microsoft.ACE.OLEDB.12.0', 'Microsoft.ACE.OLEDB.16.0') {
  try { $cn = New-Object System.Data.OleDb.OleDbConnection "Provider=$prov;Data Source=$db;Persist Security Info=False;"; $cn.Open(); break } catch { $cn = $null }
}
if (-not $cn) {
  if ([Environment]::Is64BitProcess -and -not $Relaunched) {   # драйвер Access часто 32-битный - пробуем 32-битный PowerShell
    $ps32 = Join-Path $env:WINDIR 'SysWOW64\WindowsPowerShell\v1.0\powershell.exe'
    if (Test-Path $ps32) { Say 'Пробую 32-битный PowerShell...'
      & $ps32 -NoProfile -ExecutionPolicy Bypass -Command ("& ([ScriptBlock]::Create([IO.File]::ReadAllText('" + $scriptFile + "', [Text.Encoding]::UTF8))) -Root '" + $root + "' -Relaunched" + $(if ($Auto) { ' -Auto' } else { '' }) + $(if ($Link) { " -Link '$Link'" } else { '' })); exit $LASTEXITCODE }
  }
  Say 'Не удалось открыть базу: на компьютере нет драйвера Microsoft Access Database Engine.' 'Red'
  Say 'Установите «Microsoft Access Database Engine 2016 Redistributable» с сайта Microsoft (той же разрядности, что и Office) и запустите снова.' 'Red'
  Finish 1
}

$ans = if ($Auto) { 'Y' } else { Read-Host 'Перенести в базу? Введите Y (или Д) и нажмите Enter, любая другая клавиша - отмена' }
if ($ans -notmatch '^\s*[ДдLlYy]') { Say 'Отменено, база не изменялась.'; Finish 0 }

# ---------- 3. Резервная копия ----------
$bakDir = Join-Path $dbDir 'Резервные копии'
New-Item -ItemType Directory -Path $bakDir -Force | Out-Null
$bak = Join-Path $bakDir ('Free_Db_' + (Get-Date -Format 'yyyyMMdd_HHmmss') + '.accdb')
Copy-Item -Path $db -Destination $bak
Say "Резервная копия базы: $bak" 'Green'

# ---------- помощники ----------
$tx = $null
function Cmd([string]$sql, [object[]]$vals) {
  $c = $cn.CreateCommand(); $c.CommandText = $sql; if ($tx) { $c.Transaction = $tx }
  foreach ($v in $vals) { $p = $c.CreateParameter(); if ($null -eq $v) { $p.Value = [DBNull]::Value } else { $p.Value = $v }; [void]$c.Parameters.Add($p) }
  return $c
}
function Scalar([string]$sql, [object[]]$vals = @()) { $r = (Cmd $sql $vals).ExecuteScalar(); if ($r -is [DBNull]) { return $null }; return $r }
function Exec([string]$sql, [object[]]$vals = @()) { return (Cmd $sql $vals).ExecuteNonQuery() }
$colCache = @{}
function Cols([string]$table) {   # имя столбца -> тип OleDb (11 - логический, 3 - целое, 130 - текст)
  if (-not $colCache.ContainsKey($table)) {
    $h = @{}   # столбцы узнаем из пустого запроса (GetSchema у некоторых драйверов не работает)
    $rd = (Cmd "SELECT * FROM [$table] WHERE 1=0" @()).ExecuteReader([System.Data.CommandBehavior]::SchemaOnly)
    $st = $rd.GetSchemaTable(); $rd.Close()
    foreach ($r in $st.Rows) { $ty = [string]$r['DataType']; $code = 130
      if ($ty -eq 'System.Boolean') { $code = 11 } elseif ($ty -eq 'System.Int32' -or $ty -eq 'System.Int16' -or $ty -eq 'System.Int64') { $code = 3 }
      $h[[string]$r['ColumnName']] = $code }
    $colCache[$table] = $h }
  return $colCache[$table]
}
function Conv($v, [int]$type) {
  if ($type -eq 11) { return [bool]$v }
  if ($type -eq 3 -or $type -eq 2 -or $type -eq 20) { $s = [string]$v; if ($s -match '^\s*-?\d+\s*$') { return [int]$s } else { return $null } }
  if ($null -eq $v) { return $null }
  if ($v -is [bool]) { if ($v) { return '1' } else { return '0' } }
  $s = [string]$v; if ($s.Length -gt 255) { $s = $s.Substring(0, 255) }; return $s
}
function InsertRow([string]$table, [hashtable]$h) {
  $cols = Cols $table; $names = @(); $vals = @()
  foreach ($k in $h.Keys) { if ($cols.ContainsKey($k)) { $names += "[$k]"; $vals += ,(Conv $h[$k] $cols[$k]) } }
  [void](Exec ("INSERT INTO [$table] (" + ($names -join ', ') + ") VALUES (" + ((@('?') * $names.Count) -join ', ') + ")") $vals)
}
function UpdateRow([string]$table, [hashtable]$h, [string]$keyCol, $keyVal) {
  $cols = Cols $table; $sets = @(); $vals = @()
  foreach ($k in $h.Keys) { if ($cols.ContainsKey($k) -and $k -ne $keyCol) { $sets += "[$k] = ?"; $vals += ,(Conv $h[$k] $cols[$k]) } }
  $vals += ,$keyVal
  return Exec ("UPDATE [$table] SET " + ($sets -join ', ') + " WHERE [$keyCol] = ?") $vals
}
function TableExists([string]$t) { try { [void](Scalar "SELECT COUNT(*) FROM [$t] WHERE 1=0"); return $true } catch { return $false } }
function NextId([string]$table, [string]$col) { $m = Scalar "SELECT MAX([$col]) FROM [$table]"; if ($null -eq $m) { return 1 }; return [int]$m + 1 }
function TableBase([string]$model) { return ($model -replace '[^0-9A-Za-z]', '_') }

$models = @{}   # модель -> @(таблица паспортов, таблица каталога)
$rd = (Cmd 'SELECT [Model], [Model_Pasport], [Model_Katalog] FROM [Data_base_Model_2024]' @()).ExecuteReader()
while ($rd.Read()) { if ($rd.IsDBNull(0)) { continue }; $mn = ([string]$rd[0]).Trim(); if (-not $mn -or $models.ContainsKey($mn)) { continue }
  $models[$mn] = @($(if ($rd.IsDBNull(1)) { '' } else { ([string]$rd[1]).Trim() }), $(if ($rd.IsDBNull(2)) { '' } else { ([string]$rd[2]).Trim() })) }; $rd.Close()

function NextPassId() {   # Id_Model - сквозной номер по всем таблицам паспортов
  $mx = 0
  foreach ($m in $models.Values) { if ($m[0] -and (TableExists $m[0])) { $v = Scalar "SELECT MAX([Id_Model]) FROM [$($m[0])]"; if ($null -ne $v -and [int]$v -gt $mx) { $mx = [int]$v } } }
  return $mx + 1
}
function EnsureModel([string]$model, [string]$gof, [string]$date, [string]$time) {
  $model = $model.Trim()
  if ($models.ContainsKey($model) -and $models[$model][0] -and (TableExists $models[$model][0])) { return $models[$model] }
  if ($models.ContainsKey($model)) {   # модель есть, но таблицы паспортов нет - создать таблицы и записать их имена в Data_base_Model_2024
    $fixModel = $true } else { $fixModel = $false }
  foreach ($nm in @($model, (TableBase $model))) {   # таблица уже есть под именем модели (например, 09-7FDK-557_Pasport) - взять ее
    if (TableExists ($nm + '_Pasport')) {
      $tp = $nm + '_Pasport'; $tk = $(if (TableExists ($nm + '_Katalog')) { $nm + '_Katalog' } else { '' })
      if ($fixModel) { [void](Exec 'UPDATE [Data_base_Model_2024] SET [Model_Pasport] = ?, [Model_Katalog] = ? WHERE Trim([Model]) = ?' @($tp, $tk, $model)) }
      else { InsertRow 'Data_base_Model_2024' @{ Model = $model; G_OF = $gof; Note = ''; Date_of_creation = $date; Time_of_creation = $time; Model_Pasport = $tp; Model_Katalog = $tk }; $stat.mNew++ }
      $models[$model] = @($tp, $tk); Say "  Модель ${model}: паспорта пишутся в таблицу $tp" 'Green'
      return $models[$model] }
  }
  $b = TableBase $model; $tp = $b + '_Pasport'; $tk = $b + '_Katalog'; $i = 2
  while ((TableExists $tp) -or (TableExists $tk)) { $tp = "${b}_${i}_Pasport"; $tk = "${b}_${i}_Katalog"; $i++ }
  [void](Exec ("CREATE TABLE [$tp] ([Id_Model] LONG, [Model] TEXT(255), [Frame] TEXT(255), [Nomer_wassi] LONG, [Engine] TEXT(255), [Nomer_Engine] LONG, [mast] TEXT(255), " +
    "[Lifting_Height] LONG, [God_vipuska] LONG, [Note] TEXT(255), [Date_of_creation] TEXT(255), [Time_of_creation] TEXT(255))"))
  [void](Exec ("CREATE TABLE [$tk] ([Id_Model] LONG, [Model] TEXT(255), [Division] TEXT(255), [Number_of_picture] TEXT(255), [Number_of_picture_not_complete] TEXT(255), " +
    "[Number_pic] LONG, [Cataloque_number] TEXT(255), [Cataloque_number_not_complete] TEXT(255), [Amount] TEXT(255), [Note] TEXT(255), [Date_of_creation] TEXT(255), " +
    "[Time_of_creation] TEXT(255), [Create_folder_Model] TEXT(255), [Create_folder_Division] TEXT(255), [Pdf_1] TEXT(255), [Pdf_2] TEXT(255), [Kontrol_Home_Folder] TEXT(255), " +
    "[Kontrol_Folder_Foto] TEXT(255), [Kontrol_Folder_Pdf] TEXT(255), [Kontrol_Foto] TEXT(255), [Kontrol_Pdf_1] TEXT(255), [Kontrol_Pdf_2] TEXT(255))"))
  if ($fixModel) { [void](Exec 'UPDATE [Data_base_Model_2024] SET [Model_Pasport] = ?, [Model_Katalog] = ? WHERE Trim([Model]) = ?' @($tp, $tk, $model)) }
  else { InsertRow 'Data_base_Model_2024' @{ Model = $model; G_OF = $gof; Note = ''; Date_of_creation = $date; Time_of_creation = $time; Model_Pasport = $tp; Model_Katalog = $tk }; $stat.mNew++ }
  $colCache.Remove($tp); $colCache.Remove($tk)
  $models[$model] = @($tp, $tk)
  Say "  Новая модель ${model}: созданы таблицы $tp и $tk" 'Green'
  return $models[$model]
}
function NumNote([hashtable]$h, [string]$col, [string]$label, [string]$v, [ref]$extra) {   # числовое поле: не число - в примечание
  if ($v -match '^\s*\d+\s*$') { $h[$col] = [int]$v } else { $h[$col] = $null; if ($v) { $extra.Value += "$label $v; " } }
}

# ---------- 4. Перенос в одной транзакции ----------
$stat = @{ cIns = 0; cUpd = 0; pIns = 0; pUpd = 0; mNew = 0; kFill = 0; tIns = 0; tUpd = 0; tDel = 0; tCat = 0 }
function dtPartsPs([string]$s) { if ($s -match '(\d{2}\.\d{2}\.\d{4})\D+(\d{1,2}):(\d{2})') { return @($Matches[1], ($Matches[2].PadLeft(2, '0') + ' ' + $Matches[3])) }; return @('', '') }
try {   # новые модели (таблицы) создаются до основной записи
  $today = Get-Date -Format 'dd.MM.yyyy'; $now = Get-Date -Format 'HH mm'
  foreach ($m in $mlist) { [void](EnsureModel $m.model $m.gof $today $now) }
  foreach ($p in $passports) { [void](EnsureModel $p.model $p.gof $p.date $p.time) }
} catch { Say ('ОШИБКА при создании таблиц модели: ' + $_.Exception.Message) 'Red'; $cn.Close(); Finish 1 }

# ---------- TERBERG: таблицы (создаются один раз) ----------
if ($trb) {
  try {
    if (-not (TableExists 'TERBERG_Pasport')) {
      [void](Exec ("CREATE TABLE [TERBERG_Pasport] ([Id] LONG, [Uid] TEXT(50), [Model] TEXT(255), [Subtype] TEXT(255), [Serial_No] TEXT(255), [VIN] TEXT(255), " +
        "[Date_release] TEXT(255), [Order_No] TEXT(255), [Note] TEXT(255), [Date_of_creation] TEXT(255), [Time_of_creation] TEXT(255))"))
      Say '  Создана таблица TERBERG_Pasport (паспорта машин TERBERG)' 'Green' }
    if (-not (TableExists 'TERBERG_Katalog')) {
      [void](Exec ("CREATE TABLE [TERBERG_Katalog] ([Id] LONG, [Group_Nr] TEXT(50), [Group_Name] TEXT(255), [Group_Name_EN] TEXT(255), [Group_Note] TEXT(255), [Drawing] TEXT(100), " +
        "[Pos] TEXT(20), [Cataloque_number] TEXT(100), [Amount] TEXT(50), [Name] TEXT(255), [Name_EN] TEXT(255), [Note] TEXT(255))"))
      Say '  Создана таблица TERBERG_Katalog (каталог запчастей TERBERG)' 'Green' }
  } catch { Say ('ОШИБКА при создании таблиц TERBERG: ' + $_.Exception.Message) 'Red'; $cn.Close(); Finish 1 }
}

# ---------- одинаковые паспорта (появились при прежних переносах) ----------
$PCOLS = @('Model', 'Frame', 'Nomer_wassi', 'Engine', 'Nomer_Engine', 'mast', 'Lifting_Height', 'God_vipuska', 'Note')
function SameCond() {   # условие «все поля паспорта совпадают» (пустое = пустое)
  return (($PCOLS | ForEach-Object { "IIf([$_] Is Null, '', Trim(CStr([$_]))) = ?" }) -join ' AND ') }
$dups = New-Object System.Collections.ArrayList   # @(таблица, оставить Id, удалить Id, модель)
try {
  $tabs = @($models.Values | ForEach-Object { $_[0] } | Where-Object { $_ } | Sort-Object -Unique)
  foreach ($tp in $tabs) {
    if (-not (TableExists $tp)) { continue }
    $seenP = @{}
    $rd = (Cmd ("SELECT [Id_Model], " + (($PCOLS | ForEach-Object { "[$_]" }) -join ', ') + " FROM [$tp] ORDER BY [Id_Model]") @()).ExecuteReader()
    while ($rd.Read()) {
      if ($rd.IsDBNull(0)) { continue }
      $k = (1..$PCOLS.Count | ForEach-Object { if ($rd.IsDBNull($_)) { '' } else { ([string]$rd[$_]).Trim() } }) -join [string][char]1
      $id = [int]$rd[0]
      if ($seenP.ContainsKey($k)) { [void]$dups.Add(@($tp, $seenP[$k], $id, [string]$rd[1])) } else { $seenP[$k] = $id }
    }
    $rd.Close()
  }
} catch { Say ('Не удалось проверить паспорта на повторы: ' + $_.Exception.Message) 'Yellow'; $dups.Clear() }
if ($dups.Count -gt 0) {
  Say ''
  Say "Найдены одинаковые паспорта (лишние копии): $($dups.Count)" 'Yellow'
  $dups | Group-Object { $_[3] } | ForEach-Object { Say ("  " + $_.Name + ": лишних копий " + $_.Count) 'Yellow' }
  if ($Auto) { Say 'Чтобы удалить лишние копии, запустите «Перенос_в_базу.bat» и ответьте Y.' 'Yellow' }
  else {
    $ans2 = Read-Host 'Удалить лишние копии (останется по одному паспорту)? Y (или Д) - удалить, другая клавиша - оставить'
    if ($ans2 -match '^\s*[ДдLlYy]') {
      foreach ($d in $dups) {
        [void](Exec "DELETE FROM [$($d[0])] WHERE [Id_Model] = ?" @([int]$d[2]))
        foreach ($mk in @($map.Keys)) { $mv = $map[$mk]; if ($mk.StartsWith('P') -and $mv.Count -ge 3 -and $mv[2] -eq $d[0] -and $mv[1] -eq [string]$d[2]) { $mv[1] = [string]$d[1] } }
      }
      Say "Удалено лишних копий: $($dups.Count). Резервная копия базы сделана выше." 'Green'
    } else { Say 'Копии оставлены.' }
  }
}
$tx = $cn.BeginTransaction()
try {
  foreach ($c in $catalog) {
    $ph = @($c.photos); $pd = @($c.pdfs); $any = ($ph.Count + $pd.Count) -gt 0
    $picNum = $null; if ($c.pic -match '^(\d{4})') { $picNum = [int]$Matches[1] }
    $h = @{ Model = $c.model; G_OF = $c.gof; Division = $c.asm; Number_of_picture = $c.pic; Number_of_picture_not_complete = ($c.pic -replace '[^0-9A-Za-z]', '');
      Number_pic = $picNum; Cataloque_number = $c.cat; Cataloque_number_not_complete = ($c.cat -replace '\D', ''); Amount = $c.amt; Note = $c.note;
      Date_of_creation = $c.date; Time_of_creation = $c.time; Create_folder_Model = $c.folderModel; Create_folder_Division = $c.folderDiv;
      Pdf_1 = $(if ($pd.Count -ge 1) { $pd[0] } else { '' }); Pdf_2 = $(if ($pd.Count -ge 2) { $pd[1] } else { '' });
      Kontrol_Home_Folder = $any; Kontrol_Folder_Foto = ($ph.Count -gt 0); Kontrol_Folder_Pdf = ($pd.Count -gt 0); Kontrol_Foto = ($ph.Count -gt 0);
      Kontrol_Pdf_1 = ($pd.Count -ge 1); Kontrol_Pdf_2 = ($pd.Count -ge 2) }
    for ($i = 1; $i -le 4; $i++) { $h["Foto_$i"] = $(if ($ph.Count -ge $i) { $ph[$i - 1] } else { '' }); $h["Kontrol_Foto_$i"] = ($ph.Count -ge $i) }
    $key = 'C' + $c.uid; $old = $map[$key]; $id = $null
    $rep = $null; if ($null -ne $c.replacesId -and [string]$c.replacesId -ne '') { $rep = [int]$c.replacesId }   # правка записи, которая уже была в базе
    if ($old -and (Scalar 'SELECT COUNT(*) FROM [Data_base_loaders_2024] WHERE [ID] = ?' @([int]$old[1])) -gt 0) { $id = [int]$old[1] }
    if ($null -eq $id -and $null -ne $rep -and (Scalar 'SELECT COUNT(*) FROM [Data_base_loaders_2024] WHERE [ID] = ?' @($rep)) -gt 0) { $id = $rep }
    if ($null -ne $rep -and $null -ne $id) {   # у записи из базы старые фото и PDF не трогаем, новые дописываем в свободные поля
      foreach ($k in @('Pdf_1','Pdf_2','Foto_1','Foto_2','Foto_3','Foto_4','Kontrol_Home_Folder','Kontrol_Folder_Foto','Kontrol_Folder_Pdf','Kontrol_Foto','Kontrol_Pdf_1','Kontrol_Pdf_2','Kontrol_Foto_1','Kontrol_Foto_2','Kontrol_Foto_3','Kontrol_Foto_4','Create_folder_Model','Create_folder_Division')) { $h.Remove($k) }
      if ($ph.Count + $pd.Count -gt 0) {
        $rd = (Cmd 'SELECT [Foto_1], [Foto_2], [Foto_3], [Foto_4], [Pdf_1], [Pdf_2] FROM [Data_base_loaders_2024] WHERE [ID] = ?' @($id)).ExecuteReader()
        $cur = @{}; if ($rd.Read()) { for ($j = 0; $j -lt 6; $j++) { $cur[$rd.GetName($j)] = $(if ($rd.IsDBNull($j)) { '' } else { [string]$rd[$j] }) } }; $rd.Close()
        foreach ($n in $ph) { if (@($cur['Foto_1'], $cur['Foto_2'], $cur['Foto_3'], $cur['Foto_4']) -contains $n) { continue }
          for ($j = 1; $j -le 4; $j++) { if (-not $cur["Foto_$j"]) { $cur["Foto_$j"] = $n; $h["Foto_$j"] = $n; $h["Kontrol_Foto_$j"] = $true; $h['Kontrol_Foto'] = $true; $h['Kontrol_Folder_Foto'] = $true; $h['Kontrol_Home_Folder'] = $true; break } } }
        foreach ($n in $pd) { if (@($cur['Pdf_1'], $cur['Pdf_2']) -contains $n) { continue }
          for ($j = 1; $j -le 2; $j++) { if (-not $cur["Pdf_$j"]) { $cur["Pdf_$j"] = $n; $h["Pdf_$j"] = $n; $h["Kontrol_Pdf_$j"] = $true; $h['Kontrol_Folder_Pdf'] = $true; $h['Kontrol_Home_Folder'] = $true; break } } }
      }
    }
    if ($null -eq $id) {   # без связи: такая же запись (модель + номер + рисунок) уже есть - обновить ее, а не дублировать
      $id = Scalar ("SELECT TOP 1 [ID] FROM [Data_base_loaders_2024] WHERE [Model] = ? AND IIf([Cataloque_number] Is Null, '', Trim([Cataloque_number])) = ? " +
        "AND IIf([Number_of_picture] Is Null, '', Trim([Number_of_picture])) = ?") @($c.model, $c.cat, $c.pic) }
    if ($null -ne $id) { $h['ID'] = $id; [void](UpdateRow 'Data_base_loaders_2024' $h 'ID' $id); $stat.cUpd++ }
    else { $id = NextId 'Data_base_loaders_2024' 'ID'; $h['ID'] = $id; InsertRow 'Data_base_loaders_2024' $h; $stat.cIns++ }
    # таблица каталога модели (если модель есть в Data_base_Model_2024)
    $kId = ''; $kt = ''
    if ($null -eq $rep -and $models.ContainsKey($c.model) -and $models[$c.model][1] -and (TableExists $models[$c.model][1])) {
      $kt = $models[$c.model][1]; $hk = $h.Clone(); $hk.Remove('ID')
      $kid = $null; if ($old -and $old.Count -ge 4 -and $old[2] -eq $kt -and $old[3]) { $kid = [int]$old[3]; if ((Scalar "SELECT COUNT(*) FROM [$kt] WHERE [Id_Model] = ?" @($kid)) -eq 0) { $kid = $null } }
      if ($null -ne $kid) { $hk['Id_Model'] = $kid; [void](UpdateRow $kt $hk 'Id_Model' $kid) } else { $kid = NextId $kt 'Id_Model'; $hk['Id_Model'] = $kid; InsertRow $kt $hk }
      $kId = [string]$kid
    }
    $map[$key] = @($key, [string]$id, $kt, $kId)
  }
  foreach ($p in $passports) {
    $t = EnsureModel $p.model $p.gof $p.date $p.time; $tp = $t[0]
    $extra = ''
    $h = @{ Model = $p.model; Frame = $p.frame; Engine = $p.engine; mast = $p.mast; Date_of_creation = $p.date; Time_of_creation = $p.time }
    NumNote $h 'Nomer_wassi' '№ шасси' $p.chassis ([ref]$extra); NumNote $h 'Nomer_Engine' '№ двигателя' $p.engno ([ref]$extra)
    NumNote $h 'Lifting_Height' 'высота' $p.height ([ref]$extra); NumNote $h 'God_vipuska' 'год' $p.year ([ref]$extra)
    $h['Note'] = ($extra + $p.note).Trim()
    $key = 'P' + $p.uid; $old = $map[$key]; $passId = $null
    if ($old -and $old.Count -ge 3 -and $old[2] -eq $tp -and (Scalar "SELECT COUNT(*) FROM [$tp] WHERE [Id_Model] = ?" @([int]$old[1])) -gt 0) { $passId = [int]$old[1] }
    if ($null -eq $passId -and $p.replacesSrc -eq 'db' -and $p.orig) {   # правка паспорта, который был в базе: найти его строку по прежним значениям
      $o = $p.orig
      $passId = Scalar ("SELECT TOP 1 [Id_Model] FROM [$tp] WHERE IIf([Frame] Is Null, '', [Frame]) = ? AND IIf([Engine] Is Null, '', [Engine]) = ? AND IIf([mast] Is Null, '', [mast]) = ? " +
        "AND IIf([Nomer_wassi] Is Null, '', CStr([Nomer_wassi])) = ? AND IIf([God_vipuska] Is Null, '', CStr([God_vipuska])) = ?") @($o.frame, $o.engine, $o.mast, $o.chassis, $o.year)
    }
    if ($null -eq $passId) {   # такой же паспорт уже есть в таблице - обновить его, а не добавлять копию
      $cv = @($PCOLS | ForEach-Object { $v = $h[$_]; if ($null -eq $v) { '' } else { ([string]$v).Trim() } })
      try { $passId = Scalar ("SELECT TOP 1 [Id_Model] FROM [$tp] WHERE " + (SameCond) + " ORDER BY [Id_Model]") $cv } catch { $passId = $null }
    }
    if ($null -ne $passId) { $h['Id_Model'] = $passId; [void](UpdateRow $tp $h 'Id_Model' $passId); $stat.pUpd++; $how = 'обновлен' }
    else { $passId = NextPassId; $h['Id_Model'] = $passId; InsertRow $tp $h; $stat.pIns++; $how = 'добавлен' }
    Say ("  Паспорт " + $p.model + " (рама " + $p.frame + "): " + $how + " в таблице " + $tp + ", Id_Model " + $passId)
    $map[$key] = @($key, [string]$passId, $tp)
    if ($p.gof) { [void](Exec 'UPDATE [Data_base_Model_2024] SET [G_OF] = ? WHERE [Model] = ?' @([string]$p.gof, [string]$p.model)) }   # грузоподъемность модели
  }
  # каталог модели (<модель>_Katalog): дописать номера из Data_base_loaders_2024, которых там еще нет.
  # Программа на Delphi показывает каталог модели, только если эта таблица не пустая.
  $lc = Cols 'Data_base_loaders_2024'; $KEYS = @('Cataloque_number', 'Number_of_picture', 'Note')
  foreach ($mn in @($models.Keys)) {
    $tk = $models[$mn][1]; if (-not $tk -or -not (TableExists $tk)) { continue }
    $kc = Cols $tk; $copy = @($kc.Keys | Where-Object { $_ -ne 'Id_Model' -and $_ -notlike 'Kontrol_*' -and $lc.ContainsKey($_) })   # Kontrol_* оставляем пустыми, как в строках, созданных Delphi
    if (@($KEYS | Where-Object { $copy -notcontains $_ }).Count -gt 0) { continue }
    $have = New-Object 'System.Collections.Generic.HashSet[string]'
    $rd = (Cmd ("SELECT [Cataloque_number], [Number_of_picture], [Note] FROM [$tk]") @()).ExecuteReader()
    while ($rd.Read()) { [void]$have.Add(((0..2) | ForEach-Object { if ($rd.IsDBNull($_)) { '' } else { ([string]$rd[$_]).Trim() } }) -join [string][char]1) }
    $rd.Close()
    $add = New-Object System.Collections.ArrayList
    $rd = (Cmd ("SELECT " + (($copy | ForEach-Object { "[$_]" }) -join ', ') + " FROM [Data_base_loaders_2024] WHERE Trim([Model]) = ? ORDER BY [ID]") @($mn)).ExecuteReader()
    while ($rd.Read()) {
      $h = @{}; for ($i = 0; $i -lt $rd.FieldCount; $i++) { $h[$rd.GetName($i)] = $(if ($rd.IsDBNull($i)) { $null } else { $rd[$i] }) }
      $k = ($KEYS | ForEach-Object { if ($null -eq $h[$_]) { '' } else { ([string]$h[$_]).Trim() } }) -join [string][char]1
      if ($have.Add($k)) { [void]$add.Add($h) }
    }
    $rd.Close()
    if ($add.Count -gt 0) {
      $nid = NextId $tk 'Id_Model'
      foreach ($h in $add) { $h['Id_Model'] = $nid; $nid++; InsertRow $tk $h }
      $stat.kFill += $add.Count
      Say "  Каталог модели ${mn}: в таблицу $tk добавлено номеров из общей таблицы: $($add.Count)" 'Green'
    }
  }
  # TERBERG: паспорта (по коду Uid: есть - обновить, нет - добавить), удалённые в программе - удалить, каталог - полная копия
  if ($trb) {
    $now2 = Get-Date -Format 'HH mm'; $today2 = Get-Date -Format 'dd.MM.yyyy'
    foreach ($tp2 in @($trb.passports)) {
      if (-not $tp2 -or -not $tp2.uid) { continue }
      $h = @{ Uid = [string]$tp2.uid; Model = [string]$tp2.model; Subtype = [string]$tp2.subtype; Serial_No = [string]$tp2.serial; VIN = [string]$tp2.vin
              Date_release = [string]$tp2.date; Order_No = [string]$tp2.order; Note = [string]$tp2.note }
      $tid = Scalar 'SELECT TOP 1 [Id] FROM [TERBERG_Pasport] WHERE [Uid] = ?' @([string]$tp2.uid)
      if ($null -ne $tid) { [void](UpdateRow 'TERBERG_Pasport' $h 'Id' ([int]$tid)); $stat.tUpd++ }
      else { $dd = dtPartsPs ([string]$tp2.added); $h['Date_of_creation'] = $(if ($dd[0]) { $dd[0] } else { $today2 }); $h['Time_of_creation'] = $(if ($dd[1]) { $dd[1] } else { $now2 })
        $h['Id'] = NextId 'TERBERG_Pasport' 'Id'; InsertRow 'TERBERG_Pasport' $h; $stat.tIns++ }
    }
    foreach ($ru in @($trb.removed)) { if ($ru) { $stat.tDel += Exec 'DELETE FROM [TERBERG_Pasport] WHERE [Uid] = ?' @([string]$ru) } }
    $tc = @($trb.catalog | Where-Object { $_ })
    if ($tc.Count -gt 0 -and [int](Scalar 'SELECT COUNT(*) FROM [TERBERG_Katalog]') -ne $tc.Count) {
      [void](Exec 'DELETE FROM [TERBERG_Katalog]'); $i = 1
      foreach ($c in $tc) {
        InsertRow 'TERBERG_Katalog' @{ Id = $i; Group_Nr = [string]$c.grp; Group_Name = [string]$c.grpRu; Group_Name_EN = [string]$c.grpEn; Group_Note = [string]$c.grpNote; Drawing = [string]$c.draw
          Pos = [string]$c.pos; Cataloque_number = [string]$c.cat; Amount = [string]$c.amt; Name = [string]$c.nameRu; Name_EN = [string]$c.nameEn; Note = [string]$c.note }; $i++ }
      $stat.tCat = $tc.Count
    }
  }
  $tx.Commit(); $tx = $null
} catch {
  if ($tx) { $tx.Rollback() }
  Say ('ОШИБКА: ' + $_.Exception.Message) 'Red'
  Say 'Изменения отменены, база осталась как была.' 'Red'
  $cn.Close(); Finish 1
}
$cn.Close()
$map.Values | ForEach-Object { $_ -join "`t" } | Set-Content -Path $mapFile -Encoding UTF8

Say ''
Say "Готово. Каталожные номера: добавлено $($stat.cIns), обновлено $($stat.cUpd)." 'Green'
Say "Паспорта: добавлено $($stat.pIns), обновлено $($stat.pUpd). Новых моделей в Data_base_Model_2024: $($stat.mNew)." 'Green'
Say "Каталоги моделей (<модель>_Katalog): дописано номеров из общей таблицы: $($stat.kFill)." 'Green'
if ($trb) { Say ("TERBERG: паспорта добавлено $($stat.tIns), обновлено $($stat.tUpd), удалено $($stat.tDel); каталог: " + $(if ($stat.tCat) { "записано позиций $($stat.tCat)" } else { 'без изменений' }) + '.') 'Green' }
Say "Если что-то пошло не так, верните резервную копию: $bak"
Finish 0
