# Ham ho tro skill theo-doi-tabmis. Luu file nay dang UTF-8 co BOM.
# Dung: . "D:\01. JOB\01. Mr. Tuan\Other\Training\Claude\.claude\skills\theo-doi-tabmis\tabmis-helpers.ps1"

$TABMIS_DIR  = "C:\Users\Tuanmetal32\Documents\theo doi dau tu 2026"
$TABMIS_FILE = "2. tabmis cap dau tu cong 2026.xls"

function Get-TabmisBook {
  # Ket noi Excel dang mo, tra ve workbook tabmis
  $app = [Runtime.InteropServices.Marshal]::GetActiveObject("Excel.Application")
  foreach ($w in $app.Workbooks) { if ($w.Name -eq $TABMIS_FILE) { return $w } }
  throw "File '$TABMIS_FILE' chua mo trong Excel - nho nguoi dung mo file (khong tu mo/ tu luu)."
}

function Export-SheetDump {
  # Doc 1 sheet (file dong) bang phien Excel an, chi doc; ghi ra txt. Tra ve duong dan txt.
  param([string]$FileName, [string]$SheetName, [string]$OutTxt, [int]$MaxCol = 20, [int]$MaxLen = 80)
  $app = New-Object -ComObject Excel.Application
  $app.Visible = $false; $app.DisplayAlerts = $false; $app.AskToUpdateLinks = $false
  try {
    $book = $app.Workbooks.Open((Join-Path $TABMIS_DIR $FileName), 0, $true)
    $sheet = $book.Worksheets.Item($SheetName); $ur = $sheet.UsedRange
    $nr = $ur.Row + $ur.Rows.Count - 1; $nc = [Math]::Min($ur.Column + $ur.Columns.Count - 1, $MaxCol)
    $lines = @("########## $FileName :: $SheetName [$($ur.Address(0,0))]")
    foreach ($r in 1..$nr) {
      $hid = if ($sheet.Rows.Item($r).Hidden) { "(AN)" } else { "" }
      $cells = @()
      foreach ($c in 1..$nc) { $t = $sheet.Cells.Item($r, $c).Text
        if ($t) { $t = ($t -replace "\s+", " ").Trim(); if ($t.Length -gt $MaxLen) { $t = $t.Substring(0, $MaxLen) }; if ($t) { $cells += "C$c=$t" } } }
      if ($cells) { $lines += "R$r$hid | " + ($cells -join " | ") }
    }
    $book.Close($false)
  } finally { $app.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app) }
  $lines | Out-File -Encoding utf8 $OutTxt
  return $OutTxt
}

function Get-ExtRef {
  # Tao tham chieu ngoai day du duong dan: '<dir>\[file]sheet'!A1
  param([string]$FileName, [string]$SheetName, [string]$Cell)
  return "'$TABMIS_DIR\[$FileName]$SheetName'!$Cell"
}

function Get-DecisionFormula {
  # Cong thuc so quyet dinh chuan hoa: "Quyết định số ..."
  param([string]$Ref)
  return "=""Quyết định số ""&TRIM(SUBSTITUTE(SUBSTITUTE($Ref,""Quyết định số"",""""),""Số "",""""))"
}

function Set-LinkCell {
  # Ghi cong thuc vao o, so voi gia tri cu, to vang neu lech. Kind: val | dec | name
  # Tra ve dong log (rong neu khop).
  param($Sheet, [string]$Address, [string]$Formula, [string]$Kind)
  $cell = $Sheet.Range($Address)
  $oldT = $cell.Text; $oldV = $cell.Value2
  $cell.Formula = $Formula
  $newT = $cell.Text; $newV = $cell.Value2
  if ($newT -like "#*") { return "LOI  $($Sheet.Name)!$Address -> $newT" }
  $diff = $false
  switch ($Kind) {
    "val"  { $a = 0.0; $b = 0.0; [void][double]::TryParse("$oldV", [ref]$a); [void][double]::TryParse("$newV", [ref]$b)
             if ("$oldV" -ne "" -and [Math]::Abs($a - $b) -gt 0.5) { $diff = $true } }
    "dec"  { if ($oldT.Trim() -ne "" -and (($oldT -replace "\s", "").ToLower()) -ne (($newT -replace "\s", "").ToLower())) { $diff = $true } }
    "name" { if ((($oldT -replace "[\s\.,;:]", "").ToLower()) -ne (($newT -replace "[\s\.,;:]", "").ToLower())) { return "TEN  $($Sheet.Name)!$Address | cu: $oldT | moi: $newT" } }
  }
  if ($diff) { $cell.Interior.Color = 65535; return "LECH $($Sheet.Name)!$Address | cu: $oldT | moi: $newT" }
  return ""
}

function Find-YellowCells {
  # Liet ke o dang to vang trong sheet
  param($Sheet)
  $list = @(); foreach ($c in $Sheet.UsedRange.Cells) { if ($c.Interior.Color -eq 65535) { $list += $c.Address(0,0) } }
  return ($list -join ",")
}

function Find-ErrorCells {
  # Liet ke o cong thuc loi (bo qua ham MyExcel.xlam co san)
  param($Sheet)
  $list = @(); foreach ($c in $Sheet.UsedRange.Cells) { if ($c.HasFormula -and $c.Text -like "#*" -and $c.Formula -notlike "*MyExcel*") { $list += $c.Address(0,0) } }
  return ($list -join ",")
}
