﻿# nbd_refresh.ps1 - обновление данных программы «Поиск каталожных номеров» из базы Free_Db.accdb
# Запуск: двойной щелчок по «Обновить_из_базы.bat» (лежит рядом, в папке N_B_D).
# Что делает:
#   1. Читает из базы каталожные номера (Data_base_loaders_2024), названия рисунков (Data_base_figure_name_2024),
#      модели (Data_base_Model_2024) и паспорта (таблицы <модель>_Pasport).
#   2. Заново собирает список фото и PDF из папки Files\TOYOTA\<модель>\<узел>_<номер>\.
#   3. Берет из nbd_import_map.txt список записей, которые уже перенесены в базу скриптом «Перенос_в_базу.bat»,
#      чтобы программа убрала свои копии этих записей (иначе они показывались бы дважды).
#   4. Вписывает все это в файл «Поиск каталожных номеров.html» (старая копия файла сохраняется в «Резервные копии»).
# База Access не изменяется, она только читается.
param([string]$Root = '', [switch]$Relaunched, [switch]$Auto)   # -Auto: запуск кнопкой из программы, без вопросов
$ErrorActionPreference = 'Stop'
if (-not $Root) { $Root = Split-Path -Parent $MyInvocation.MyCommand.Path }
$root    = $Root.TrimEnd('\')
$scriptFile = Join-Path $root 'nbd_refresh.ps1'
$dbDir   = Join-Path $root 'Data base of these loaders'
$db      = Join-Path $dbDir 'Free_Db.accdb'
$logFile = Join-Path $root 'nbd_import_log.txt'
$mapFile = Join-Path $root 'nbd_import_map.txt'
$BEGIN = '/*NBD_DB_BEGIN*/'; $END = '/*NBD_DB_END*/'

function Say([string]$s, [string]$c = 'Gray') { Write-Host $s -ForegroundColor $c; Add-Content -Path $logFile -Value $s -Encoding UTF8 }
function Finish([int]$code) { if ($cn -and $cn.State -eq 'Open') { $cn.Close() }; Write-Host ''; if ($Auto -and $code -eq 0) { Start-Sleep -Seconds 2; exit 0 }; Read-Host 'Нажмите Enter, чтобы закрыть окно' | Out-Null; exit $code }

Say ''
Say ('===== ' + (Get-Date -Format 'dd.MM.yyyy HH:mm:ss') + ' - обновление программы из базы =====') 'White'
if (-not (Test-Path $db)) { Say "Не найдена база: $db" 'Red'; Finish 1 }

# ---------- 1. Файл программы ----------
$html = Join-Path $root 'Поиск каталожных номеров.html'
if (-not (Test-Path $html) -or -not ([IO.File]::ReadAllText($html, [Text.Encoding]::UTF8).Contains($BEGIN))) {
  $html = $null
  foreach ($f in Get-ChildItem -Path $root -Filter '*.html' -File) { if ([IO.File]::ReadAllText($f.FullName, [Text.Encoding]::UTF8).Contains($BEGIN)) { $html = $f.FullName; break } }
}
if (-not $html) { Say 'В папке не найден файл программы версии 1.65 или новее («Поиск каталожных номеров.html»). Скопируйте его в эту папку.' 'Red'; Finish 1 }
Say "Файл программы: $html"

# ---------- 2. Подключение к базе (только чтение) ----------
Add-Type -AssemblyName System.Data
$cn = $null
foreach ($prov in 'Microsoft.ACE.OLEDB.12.0', 'Microsoft.ACE.OLEDB.16.0') {
  try { $cn = New-Object System.Data.OleDb.OleDbConnection "Provider=$prov;Data Source=$db;Mode=Read;Persist Security Info=False;"; $cn.Open(); break } catch { $cn = $null }
}
if (-not $cn) {
  if ([Environment]::Is64BitProcess -and -not $Relaunched) {   # драйвер Access часто 32-битный - пробуем 32-битный PowerShell
    $ps32 = Join-Path $env:WINDIR 'SysWOW64\WindowsPowerShell\v1.0\powershell.exe'
    if (Test-Path $ps32) { Say 'Пробую 32-битный PowerShell...'
      & $ps32 -NoProfile -ExecutionPolicy Bypass -Command ("& ([ScriptBlock]::Create([IO.File]::ReadAllText('" + $scriptFile + "', [Text.Encoding]::UTF8))) -Root '" + $root + "' -Relaunched" + $(if ($Auto) { ' -Auto' } else { '' })); exit $LASTEXITCODE }
  }
  Say 'Не удалось открыть базу. Если она открыта в Access, закройте ее. Если на компьютере нет драйвера Microsoft Access Database Engine,' 'Red'
  Say 'установите «Microsoft Access Database Engine 2016 Redistributable» с сайта Microsoft (той же разрядности, что и Office).' 'Red'
  Finish 1
}

# ---------- помощники ----------
function Rows([string]$sql) {   # строки запроса: список словарей «столбец -> текст» (пустое значение = '')
  $c = $cn.CreateCommand(); $c.CommandText = $sql; $rd = $c.ExecuteReader(); $list = New-Object System.Collections.ArrayList
  while ($rd.Read()) { $h = @{}; for ($i = 0; $i -lt $rd.FieldCount; $i++) { $h[$rd.GetName($i)] = $(if ($rd.IsDBNull($i)) { '' } else { ([string]$rd[$i]).Trim() }) }; [void]$list.Add($h) }
  $rd.Close(); return ,$list
}
function TableExists([string]$t) { try { $c = $cn.CreateCommand(); $c.CommandText = "SELECT COUNT(*) FROM [$t] WHERE 1=0"; [void]$c.ExecuteScalar(); return $true } catch { return $false } }
function DateStr($v) {   # дата создания записи как дд.мм.гггг (для столбца «Дата создания / изменения»)
  if ($v -is [DateTime]) { return $v.ToString('dd.MM.yyyy') }
  if ($null -eq $v -or $v -is [DBNull]) { return '' }
  $t = ([string]$v).Trim()
  $m = [regex]::Match($t, '^(\d{1,2})/(\d{1,2})/(\d{4})')   # поле «Дата/время» Access приходит как ММ/дд/гггг
  if ($m.Success) { return $m.Groups[2].Value.PadLeft(2, '0') + '.' + $m.Groups[1].Value.PadLeft(2, '0') + '.' + $m.Groups[3].Value }
  if ($t -match '^\d{1,2}\.\d{1,2}\.\d{4}') { return $Matches[0] }
  return ''   # не дата (например «Panel7» в старых записях)
}
function J([string]$s) {   # строка для JavaScript
  if ($null -eq $s) { $s = '' }
  $s = $s.Replace('\', '\\').Replace('"', '\"').Replace("`r", '\r').Replace("`n", '\n').Replace("`t", '\t').Replace('</', '<\/')
  $s = [regex]::Replace($s, '[\x00-\x1f

]', ' ')
  return '"' + $s + '"'
}
$REN = @{ '09-7FDK-456' = '09-7FDK-457' }   # опечатка в базе (решение от 05.12.2026)
function Mdl([string]$m) { if ($REN.ContainsKey($m)) { return $REN[$m] }; return $m }

try {
  # ---------- 3. Названия рисунков ----------
  $fig = @{}; $figOrder = New-Object System.Collections.ArrayList
  foreach ($x in (Rows 'SELECT [Number_pic], [Figure_name_list] FROM [Data_base_figure_name_2024]')) {
    $k = $x['Number_pic'].PadLeft(4, '0'); if (-not $fig.ContainsKey($k)) { [void]$figOrder.Add($k) }; $fig[$k] = $x['Figure_name_list'] }

  # ---------- 4. Фото и PDF из папки Files ----------
  $base = Join-Path $root 'Files'; $pre = 'Files'
  if (Test-Path (Join-Path $base 'TOYOTA')) { $base = Join-Path $base 'TOYOTA'; $pre = 'Files/TOYOTA' }
  $photos = @{}   # каталожный номер -> список @(модель, путь)
  $nFiles = 0
  if (Test-Path $base) {
    $mds = @(Get-ChildItem -Path $base -Directory | ForEach-Object { $_.Name }); [Array]::Sort($mds, [StringComparer]::Ordinal)
    foreach ($model in $mds) {
      $subs = @(Get-ChildItem -LiteralPath (Join-Path $base $model) -Directory | ForEach-Object { $_.Name }); [Array]::Sort($subs, [StringComparer]::Ordinal)
      foreach ($sub in $subs) {
        $m = [regex]::Match($sub, '_(\w{5}-\w{5}-\w{2})$'); if (-not $m.Success) { continue }
        $cat = $m.Groups[1].Value
        $fns = @(Get-ChildItem -LiteralPath (Join-Path (Join-Path $base $model) $sub) -File | ForEach-Object { $_.Name }); [Array]::Sort($fns, [StringComparer]::Ordinal)
        foreach ($fn in $fns) {
          $lo = $fn.ToLower()
          if ($lo.EndsWith('.jpg') -or $lo.EndsWith('.jpeg') -or $lo.EndsWith('.png') -or $lo.EndsWith('.pdf')) {
            if (-not $photos.ContainsKey($cat)) { $photos[$cat] = New-Object System.Collections.ArrayList }
            [void]$photos[$cat].Add(@($model, "$pre/$model/$sub/$fn")); $nFiles++ }
        }
      }
    }
  } else { Say "Папка с фото не найдена: $base (фото в программе показываться не будут)" 'Yellow' }

  # ---------- 5. Каталожные номера ----------
  $sb = New-Object System.Text.StringBuilder
  [void]$sb.Append('const DATA={"fig":{')
  $first = $true
  foreach ($k in $figOrder) { if (-not $first) { [void]$sb.Append(',') }; $first = $false; [void]$sb.Append((J $k) + ':' + (J $fig[$k])) }
  [void]$sb.Append('},"rows":[')
  $seen = New-Object 'System.Collections.Generic.HashSet[string]'
  $nRows = 0; $loaders = Rows 'SELECT * FROM [Data_base_loaders_2024]'
  $catModels = @{}   # модели из каталога -> грузоподъемности
  foreach ($x in $loaders) {
    $cat = $x['Cataloque_number']; $pic = $x['Number_of_picture']; $model = Mdl $x['Model']
    if (-not $catModels.ContainsKey($model)) { $catModels[$model] = New-Object System.Collections.ArrayList }
    if ($x['G_OF'] -and -not $catModels[$model].Contains($x['G_OF'])) { [void]$catModels[$model].Add($x['G_OF']) }
    if (-not $cat -and -not $pic) { continue }
    $div = [regex]::Replace($x['Division'], '\s+\d+$', '')
    if ($div -and $div -ne 'Нет данных' -and $div -notmatch '^\d+$') { $asm = $div }
    else { $asm = $fig[$pic.Substring(0, [Math]::Min(4, $pic.Length))]; if (-not $asm) { $asm = 'Нет данных' } }
    $note = $x['Note']
    if (-not $seen.Add(($model, $pic, $cat, $note) -join [string][char]1)) { continue }   # повтор той же записи - пропустить
    $ph = $photos[$cat]; $own = @(); $all = @()
    if ($ph) { foreach ($p in $ph) { $all += $p[1]; if ($p[0] -eq $model) { $own += $p[1] } } }
    if ($own.Count -eq 0) { $own = $all }
    $id = $(if ($x['ID'] -match '^\d+$') { $x['ID'] } else { 'null' })
    if ($nRows -gt 0) { [void]$sb.Append(',') }
    [void]$sb.Append('[' + (J $model) + ',' + (J $asm) + ',' + (J $pic) + ',' + (J $cat) + ',' + (J $x['Amount']) + ',' + (J $note) + ',[' +
      (($own | ForEach-Object { J $_ }) -join ',') + '],' + $id + ',' + (J $x['Create_folder_Division']) + ',' + (J (DateStr $x['Date_of_creation'])) + ']')
    $nRows++
  }
  [void]$sb.Append(']};' + "`n")

  # ---------- 6. Модели и паспорта ----------
  $PF = @('frame', 'chassis', 'engine', 'engno', 'mast', 'height', 'year', 'note')
  $pass = New-Object System.Collections.ArrayList; $known = @{}; $nPass = 0
  foreach ($m in (Rows 'SELECT * FROM [Data_base_Model_2024]')) {
    $model = $m['Model']; if (-not $model) { continue }; $known[$model] = 1
    $head = '"model":' + (J $model) + ',"gof":' + (J $m['G_OF']) + ',"mnote":' + (J $m['Note'])
    $tp = $m['Model_Pasport']; $cnt = 0
    if ($tp -and (TableExists $tp)) {
      foreach ($p in (Rows "SELECT * FROM [$tp]")) {
        $v = @{ frame = $p['Frame']; chassis = $p['Nomer_wassi']; engine = $p['Engine']; engno = $p['Nomer_Engine']; mast = $p['mast']
                height = $p['Lifting_Height']; year = $p['God_vipuska']; note = $p['Note'] }
        [void]$pass.Add('{' + $head + ',' + (($PF | ForEach-Object { (J $_) + ':' + (J $v[$_]) }) -join ',') + ',"cdate":' + (J (DateStr $p['Date_of_creation'])) + ',"sid":' + (J ("p:${tp}:" + $p['Id_Model'])) + '}')
        $cnt++; $nPass++ }
    }
    if ($cnt -eq 0) { [void]$pass.Add('{' + $head + ',' + (($PF | ForEach-Object { (J $_) + ':""' }) -join ',') + ',"sid":' + (J "m:$model") + '}') }
  }
  $only = @($catModels.Keys | Where-Object { $_ -and -not $known.ContainsKey($_) }); [Array]::Sort($only, [StringComparer]::Ordinal)
  foreach ($model in $only) {   # модели, которые есть только в каталоге
    $g = @($catModels[$model]); [Array]::Sort($g, [StringComparer]::Ordinal); $gof = $g -join ', '; $src = 'база'
    if (-not $gof) { $src = 'обозначение'; if ($model -cmatch '[A-Z]+(\d)(\d)\b') { $gof = $Matches[1] + '.' + $Matches[2] } }
    [void]$pass.Add('{"model":' + (J $model) + ',"gof":' + (J $gof) + ',' + (($PF | ForEach-Object { (J $_) + ':""' }) -join ',') +
      ',"src":"catalog","gofsrc":' + (J $src) + ',"sid":' + (J "m:$model") + '}')
  }
  [void]$sb.Append('const DB_PASS=[' + ($pass -join ',') + '];' + "`n")

  # ---------- 6a. Паспорта TERBERG (таблица TERBERG_Pasport, создаётся скриптом переноса) ----------
  $nTrb = -1
  if (TableExists 'TERBERG_Pasport') {
    $tl = New-Object System.Collections.ArrayList
    foreach ($r in (Rows 'SELECT * FROM [TERBERG_Pasport] ORDER BY [Id]')) {
      [void]$tl.Add('{"id":' + $(if ($r['Id'] -match '^\d+$') { $r['Id'] } else { 'null' }) + ',"uid":' + (J $r['Uid']) + ',"model":' + (J $r['Model']) + ',"gof":' + (J $r['Subtype']) +
        ',"frame":' + (J $r['Serial_No']) + ',"chassis":' + (J $r['VIN']) + ',"year":' + (J $r['Date_release']) + ',"order":' + (J $r['Order_No']) + ',"note":' + (J $r['Note']) + ',"cdate":' + (J (DateStr $r['Date_of_creation'])) + '}') }
    [void]$sb.Append('const NBD_TRB_DB=[' + ($tl -join ',') + '];' + "`n"); $nTrb = $tl.Count
  } else { [void]$sb.Append('const NBD_TRB_DB=null;' + "`n") }
} catch { Say ('ОШИБКА при чтении базы: ' + $_.Exception.Message) 'Red'; Finish 1 }
$cn.Close()

# ---------- 7. Записи, уже перенесенные в базу ----------
$ic = @(); $ip = @()
if (Test-Path $mapFile) {
  foreach ($line in (Get-Content $mapFile -Encoding UTF8)) {
    $f = $line -split "`t"; if ($f.Count -lt 2 -or $f[1] -notmatch '^\d+$') { continue }
    if ($f[0].StartsWith('C')) { $ic += (J $f[0].Substring(1)) + ':' + $f[1] }
    elseif ($f[0].StartsWith('P') -and $f.Count -ge 3) { $ip += (J $f[0].Substring(1)) + ':[' + $f[1] + ',' + (J $f[2]) + ']' }
  }
}
[void]$sb.Append('const NBD_IMPORTED={"C":{' + ($ic -join ',') + '},"P":{' + ($ip -join ',') + '}};' + "`n")
[void]$sb.Append('const NBD_DB_INFO={"built":' + (J (Get-Date -Format 'dd.MM.yyyy HH:mm')) + '};' + "`n")

# ---------- 8. Запись в файл программы ----------
try {
  $text = [IO.File]::ReadAllText($html, [Text.Encoding]::UTF8)
  $a = $text.IndexOf($BEGIN); $b = $text.IndexOf($END)
  if ($a -lt 0 -or $b -lt $a) { Say 'В файле программы не найдены метки данных. Нужна версия 1.65 или новее.' 'Red'; Finish 1 }
  $new = $text.Substring(0, $a + $BEGIN.Length) + "`n" + $sb.ToString() + $text.Substring($b)
  $bakDir = Join-Path $dbDir 'Резервные копии'
  New-Item -ItemType Directory -Path $bakDir -Force | Out-Null
  $bak = Join-Path $bakDir ('Программа_' + (Get-Date -Format 'yyyyMMdd_HHmmss') + '.html')
  Copy-Item -LiteralPath $html -Destination $bak
  [IO.File]::WriteAllText($html, $new, (New-Object System.Text.UTF8Encoding $false))
} catch { Say ('ОШИБКА при записи файла программы: ' + $_.Exception.Message) 'Red'; Finish 1 }

Say ''
Say "Готово. Каталожных номеров: $nRows, паспортов: $nPass, моделей только из каталога: $($only.Count), файлов фото и PDF: $nFiles." 'Green'
if ($nTrb -ge 0) { Say "TERBERG: паспортов в базе (TERBERG_Pasport): $nTrb." 'Green' }
Say "Уже перенесено в базу скриптом: номеров $($ic.Count), паспортов $($ip.Count) - программа уберет свои копии этих записей." 'Green'
Say "Старая копия программы: $bak"
Say 'Закройте программу в браузере (если открыта) и откройте снова.' 'Cyan'
Finish 0