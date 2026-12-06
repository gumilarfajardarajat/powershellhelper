$orgUrl      = "YOUR ORGANIZATION URL"  # Contoh: https://dev.azure.com/yourorganization
$project     = "YOUR PROJECT NAME"       # Contoh: MyProject
$workItemIds = @(18584, 18637)   # Isi satu atau beberapa Work Item ID
$pat         = "YOUR PERSONAL ACCESS TOKEN"  # Buat PAT di https://dev.azure.com/yourorganization/_usersSettings/tokens
$exportExcel = $true            # $true = ekspor ke Excel/CSV, $false = tampil di konsol

# Aturan sorting berurutan (dari prioritas pertama ke berikutnya)
# Kosongkan @() jika tidak ingin melakukan sorting
$sortRules = @(
    @{ Column = "WorkItemId"; Descending = $true }
    @{ Column = "Changeset";  Descending = $true }
)

$base64Auth = [Convert]::ToBase64String([Text.Encoding]::ASCII.GetBytes(":$pat"))
$headers    = @{ Authorization = "Basic $base64Auth" }

# 1. Ambil daftar changeset ID dari masing-masing work item dan ambil daftar filenya
$allFiles = foreach ($wiId in $workItemIds) {
    $uri = "$orgUrl/$project/_apis/wit/workitems/$wiId`?`$expand=relations&api-version=7.1"
    $response = Invoke-RestMethod -Uri $uri -Headers $headers -Method Get

    $changesetIds = $response.relations |
        Where-Object { $_.rel -eq "ArtifactLink" -and $_.url -match "vstfs:///VersionControl/Changeset/(\d+)" } |
        ForEach-Object {
            if ($_.url -match "vstfs:///VersionControl/Changeset/(\d+)") {
                [int]$matches[1]
            }
        } | Sort-Object -Unique

    foreach ($cs in $changesetIds) {
        $changesUri = "$orgUrl/_apis/tfvc/changesets/$cs/changes?`$top=500&api-version=7.1"
        $changesResponse = Invoke-RestMethod -Uri $changesUri -Headers $headers -Method Get

        $changesResponse.value |
            Where-Object { -not $_.item.isFolder } |
            Select-Object `
                @{N='WorkItemId'; E={[int]$wiId}}, `
                @{N='Changeset'; E={[int]$cs}}, `
                changeType, `
                @{N='FilePath'; E={$_.item.path}}, `
                @{N='Version'; E={[int]$_.item.version}}
    }
}

# 2. Terapkan multi-kolom sorting berdasarkan $sortRules
$validColumns = @("WorkItemId", "Changeset", "changeType", "FilePath", "Version")

if ($sortRules -and $sortRules.Count -gt 0) {
    $sortExpressions = foreach ($rule in $sortRules) {
        $col = $rule.Column
        $desc = [bool]$rule.Descending

        if ($validColumns -contains $col) {
            @{
                Expression = [scriptblock]::Create("`$_.$col")
                Descending = $desc
            }
        }
        else {
            Write-Warning "Kolom '$col' tidak dikenali. Pilihan valid: $($validColumns -join ', '). Kolom ini dilewati."
        }
    }

    if ($sortExpressions -and $sortExpressions.Count -gt 0) {
        $allFiles = $allFiles | Sort-Object -Property $sortExpressions
    }
}

# 3. Tampilkan di konsol atau ekspor ke Excel berdasarkan $exportExcel
$filePrefix = "wi-" + ($workItemIds -join "-")

if ($exportExcel) {
    $excelPath = ".\$filePrefix-changesets-files.xlsx"

    if (Get-Module -ListAvailable -Name ImportExcel) {
        $allFiles | Export-Excel -Path $excelPath -WorksheetName "Files" -AutoSize -FreezeTopRow -BoldTopRow
        Write-Host "Berhasil diekspor ke Excel: $excelPath" -ForegroundColor Green
    }
    else {
        $csvPath = ".\$filePrefix-changesets-files.csv"
        $allFiles | Export-Csv -Path $csvPath -NoTypeInformation -Encoding UTF8
        Write-Warning "Modul 'ImportExcel' belum terinstal. Data disimpan ke CSV: $csvPath"
    }
}
else {
    $allFiles | Format-Table -AutoSize
}