param(
    [string]$ProjectPath = "",
    [string]$ConfigPath = ""
)

$ErrorActionPreference = "Stop"

if ([string]::IsNullOrWhiteSpace($ProjectPath)) {
    $ProjectPath = Join-Path $PSScriptRoot "..\ExcelSqlCli.csproj"
}

function Invoke-ExcelSql {
    param(
        [string]$Folder,
        [string]$Query
    )

    $output = & dotnet run --project $ProjectPath -- -d $Folder -q $Query --header-row 1 --data-row 4 2>&1
    if ($LASTEXITCODE -ne 0) {
        throw "命令失败：$Query`n$output"
    }

    return ($output -join "`n")
}

function Assert-Contains {
    param(
        [string]$Text,
        [string]$Expected,
        [string]$CaseName
    )

    if (-not $Text.Contains($Expected)) {
        throw "[$CaseName] 未找到期望内容：$Expected`n实际输出：`n$Text"
    }

    Write-Host "[PASS] $CaseName"
}

function Assert-NotContains {
    param(
        [string]$Text,
        [string]$Unexpected,
        [string]$CaseName
    )

    if ($Text.Contains($Unexpected)) {
        throw "[$CaseName] found unexpected content: $Unexpected`nOutput:`n$Text"
    }

    Write-Host "[PASS] $CaseName"
}

function Assert-Before {
    param(
        [string]$Text,
        [string]$First,
        [string]$Second,
        [string]$CaseName
    )

    $firstIndex = $Text.IndexOf($First, [StringComparison]::Ordinal)
    $secondIndex = $Text.IndexOf($Second, [StringComparison]::Ordinal)
    if ($firstIndex -lt 0 -or $secondIndex -lt 0 -or $firstIndex -ge $secondIndex) {
        throw "[$CaseName] expected '$First' before '$Second'`nOutput:`n$Text"
    }

    Write-Host "[PASS] $CaseName"
}

if ([string]::IsNullOrWhiteSpace($ConfigPath)) {
    $localProjectNConfig = "E:\Projects\ProjectN-Config\Origin\TestConfig"
    if (Test-Path -LiteralPath $localProjectNConfig) {
        $ConfigPath = $localProjectNConfig
    }
    else {
        throw "Please pass -ConfigPath with a ProjectN-Config Origin\TestConfig folder."
    }
}

if (-not (Test-Path -LiteralPath $ConfigPath)) {
    throw "ProjectN-Config test folder not found: $ConfigPath"
}

$tables = Invoke-ExcelSql -Folder $ConfigPath -Query "show tables"
Assert-Contains -Text $tables -Expected "ItemConfig.GameItemConfig" -CaseName "scan tables recursively"

$metaRoot = Join-Path ([System.IO.Path]::GetTempPath()) ("ExcelSqlCliMetaTests_" + [Guid]::NewGuid().ToString("N"))
New-Item -ItemType Directory -Path $metaRoot | Out-Null

try {
    # Unity 会为 Excel 配置生成 .meta 旁路文件，扫描时必须忽略，不能交给 NPOI 当 workbook 打开。
    Set-Content -LiteralPath (Join-Path $metaRoot "Ignored.xlsx.meta") -Value "fileFormatVersion: 2" -Encoding UTF8
    $metaTables = Invoke-ExcelSql -Folder $metaRoot -Query "show tables"
    Assert-NotContains -Text $metaTables -Unexpected "Ignored" -CaseName "ignore unity excel meta files"
}
finally {
    Remove-Item -LiteralPath $metaRoot -Recurse -Force -ErrorAction SilentlyContinue
}

$describe = Invoke-ExcelSql -Folder $ConfigPath -Query "describe ItemConfig.GameItemConfig"
Assert-Contains -Text $describe -Expected "Name" -CaseName "describe config columns"

$select = Invoke-ExcelSql -Folder $ConfigPath -Query "select ID, Name, Type from ItemConfig.GameItemConfig where ID = 1"
Assert-Contains -Text $select -Expected "HalfStack" -CaseName "select real config row"

$likePrefixSelect = Invoke-ExcelSql -Folder $ConfigPath -Query "select ID, Name from ItemConfig.GameItemConfig where Name like 'half%'"
Assert-Contains -Text $likePrefixSelect -Expected "HalfStack" -CaseName "select with LIKE prefix wildcard"

$likeSingleCharacterSelect = Invoke-ExcelSql -Folder $ConfigPath -Query "select ID, Name from ItemConfig.GameItemConfig where Name LIKE 'H_lfStack'"
Assert-Contains -Text $likeSingleCharacterSelect -Expected "HalfStack" -CaseName "select with LIKE single-character wildcard"

$join = Invoke-ExcelSql -Folder $ConfigPath -Query "select i.ID, i.Name, s.Sprite from ItemConfig.GameItemConfig i join ItemSpriteConfig.GameItemSpriteConfig s on i.ID = s.ID where i.ID = 1"
Assert-Contains -Text $join -Expected "Pnl_qipan_banzhegai" -CaseName "join real config tables"

$tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ("ExcelSqlCliTests_" + [Guid]::NewGuid().ToString("N"))
New-Item -ItemType Directory -Path $tempRoot | Out-Null

try {
    # 修改类测试只复制必要的 Excel，保护 ProjectN-Config 原始配置不被测试污染。
    Copy-Item -LiteralPath (Join-Path $ConfigPath "Map\ItemConfig.xlsx") -Destination $tempRoot

    Invoke-ExcelSql -Folder $tempRoot -Query "insert into ItemConfig.GameItemConfig (ID, Name) values (999998, 'CliInsertedAtRow') at row 4" | Out-Null
    $positionedInsertSelect = Invoke-ExcelSql -Folder $tempRoot -Query "select ID, Name from ItemConfig.GameItemConfig"
    Assert-Before -Text $positionedInsertSelect -First "CliInsertedAtRow" -Second "HalfStack" -CaseName "insert at specified excel row"

    Invoke-ExcelSql -Folder $tempRoot -Query "insert into ItemConfig.GameItemConfig (ID, Name, Desc, Type, SubType, ChainConfig, Level, Hp, Moveable, Obstacle, Size, MapId, Prefab, PrizeBase) values (999999, 'CliTest', 'CliTestDesc', 'TestType', '', '', 1, 1, true, false, 1, 1, '', '')" | Out-Null
    $insertedSelect = Invoke-ExcelSql -Folder $tempRoot -Query "select ID, Name from ItemConfig.GameItemConfig where ID = 999999"
    Assert-Contains -Text $insertedSelect -Expected "CliTest" -CaseName "insert temp copy row"

    $orderedSelect = Invoke-ExcelSql -Folder $tempRoot -Query "select ID, Name from ItemConfig.GameItemConfig where Name like 'Cli%' order by ID desc"
    Assert-Before -Text $orderedSelect -First "CliTest" -Second "CliInsertedAtRow" -CaseName "order by numeric column descending"

    Invoke-ExcelSql -Folder $tempRoot -Query "update ItemConfig.GameItemConfig set Name = 'CliTestUpdated' where ID = 999999" | Out-Null

    $updatedSelect = Invoke-ExcelSql -Folder $tempRoot -Query "select ID, Name from ItemConfig.GameItemConfig where ID = 999999"
    Assert-Contains -Text $updatedSelect -Expected "CliTestUpdated" -CaseName "update temp copy row"

    Invoke-ExcelSql -Folder $tempRoot -Query "delete from ItemConfig.GameItemConfig where ID = 999999" | Out-Null
    $deletedSelect = Invoke-ExcelSql -Folder $tempRoot -Query "select ID, Name from ItemConfig.GameItemConfig where ID = 999999"
    Assert-NotContains -Text $deletedSelect -Unexpected "CliTestUpdated" -CaseName "delete temp copy row"
}
finally {
    Remove-Item -LiteralPath $tempRoot -Recurse -Force -ErrorAction SilentlyContinue
}

Write-Host "All tests passed."
