param(
    [Parameter(Mandatory=$true)]
    [string]$WorkbookPath
)

$ErrorActionPreference = 'Stop'

function Open-WorkbookWithRetry($excel, $path, [bool]$readOnly) {
    for ($i = 1; $i -le 10; $i++) {
        try {
            $workbook = $excel.Workbooks.Open($path, 0, $readOnly)
            if ($null -ne $workbook) {
                return $workbook
            }
        } catch {
            if ($i -eq 10) {
                throw
            }
        }
        Start-Sleep -Seconds 2
    }
    throw 'Workbook open returned null'
}

function Invoke-WithRetry([scriptblock]$Action, [int]$Attempts = 20) {
    for ($i = 1; $i -le $Attempts; $i++) {
        try {
            return & $Action
        } catch {
            if ($i -eq $Attempts -or $_.Exception.Message -notmatch 'Call was rejected by callee|RPC_E_CALL_REJECTED') {
                throw
            }
            Start-Sleep -Milliseconds 750
        }
    }
}

$resolvedPath = (Resolve-Path $WorkbookPath).Path
$formulaJson = python .\scripts\report_formula_data.py
$items = $formulaJson | ConvertFrom-Json
$excel = $null

try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.AskToUpdateLinks = $false

    $workbook = Open-WorkbookWithRetry $excel $resolvedPath $false

    foreach ($item in $items) {
        $worksheet = $workbook.Worksheets.Item($item.sheet)
        if ($item.clear) {
            $worksheet.Range($item.clear).ClearContents() | Out-Null
        }
        try {
            $worksheet.Range($item.cell).Formula2 = $item.formula
        } catch {
            throw "Failed to set $($item.sheet)!$($item.cell): $($_.Exception.Message)`n$($item.formula)"
        }
    }

    $targets = @(
        @('Reports', 'A4:C80'),
        @('Reports', 'F4:J80'),
        @('Reports', 'K4:N80'),
        @('Reports', 'O4:S80'),
        @('Reports', 'T4:X80'),
        @('Reports', 'Y4:AC80'),
        @('Reports', 'AD4:AK80'),
        @('Reports', 'AL4:AR80'),
        @('WIP-Jira Importer', 'A16:H120')
    )

    foreach ($target in $targets) {
        Invoke-WithRetry { $workbook.Worksheets.Item($target[0]).Range($target[1]).Calculate() | Out-Null } | Out-Null
    }

    Start-Sleep -Seconds 3

    $errors = @()
    $checkCells = @(
        @('Reports', 'B5'), @('Reports', 'A6'), @('Reports', 'B6'), @('Reports', 'C6'),
        @('Reports', 'K6'), @('Reports', 'M6'), @('Reports', 'N6'),
        @('Reports', 'O6'), @('Reports', 'R6'), @('Reports', 'S6'),
        @('Reports', 'T6'), @('Reports', 'W6'), @('Reports', 'X6'),
        @('Reports', 'Y6'), @('Reports', 'AB6'), @('Reports', 'AC6'),
        @('Reports', 'AD6'), @('Reports', 'AJ6'), @('Reports', 'AK6'),
        @('Reports', 'AL6'), @('Reports', 'AQ6'), @('Reports', 'AR6'),
        @('Reports', 'F11'), @('Reports', 'G11'), @('Reports', 'H11'),
        @('WIP-Jira Importer', 'A16'), @('WIP-Jira Importer', 'G16')
    )

    foreach ($checkCell in $checkCells) {
        $worksheet = $workbook.Worksheets.Item($checkCell[0])
        $cell = $worksheet.Range($checkCell[1])
        $text = [string](Invoke-WithRetry { $cell.Text })
        if ($text -match '^#(REF!|DIV/0!|VALUE!|NAME\?|N/A|SPILL!|CALC!)$') {
            $errors += [pscustomobject]@{
                Sheet = $worksheet.Name
                Cell = $cell.Address($false, $false)
                Text = $text
                Formula = [string](Invoke-WithRetry { $cell.Formula2 })
            }
        }
    }

    Invoke-WithRetry { $workbook.Save() | Out-Null } | Out-Null
    Invoke-WithRetry { $workbook.Close($true) | Out-Null } | Out-Null

    if ($errors.Count -gt 0) {
        $errors | Select-Object -First 50 | Format-Table -AutoSize -Wrap
        exit 2
    }

    'FORMULA2_PATCH_OK'
} finally {
    if ($null -ne $excel) {
        try {
            $excel.Quit() | Out-Null
        } catch {
        }
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
