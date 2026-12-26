
$ErrorActionPreference = "Stop"

$projectFolder = $PSScriptRoot
$outputFolder = Join-Path $projectFolder "dist"
$outputFile = Join-Path $outputFolder "EPLAN_Main.cs"

New-Item -ItemType Directory -Force -Path $outputFolder |
    Out-Null

# Common namespaces used by all modules
$header = @"
// Automatically generated EPLAN script
using System;
using System.IO;
using System.Collections.Generic;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Eplan.EplApi.ApplicationFramework;
using Eplan.EplApi.Scripting;
using System.Text;
using Eplan.EplApi.DataModel;

"@

# Source files in dependency order
$sourceFiles = @(
    "Core/ExcelFileSelector.cs",
    "Core/ExcelReader.cs",
    "Core/EplanActionRunner.cs",
    "Project/ProjectPropertyMapping.cs",
    "Project/ProjectPropertyMapper.cs",
    "Project/ProjectInfoService.cs",
    "Pages/PageListRecord.cs",
    "Pages/PageListReader.cs",
    "Pages/PageListService.cs",
    "Pages/PageDataModelService.cs",
    "Core/ApiAssemblyChecker.cs",
    "Main.cs"
)

$content = New-Object System.Text.StringBuilder

[void]$content.AppendLine($header)

foreach ($relativePath in $sourceFiles)
{
    $filePath = Join-Path $projectFolder $relativePath

    if (!(Test-Path $filePath))
    {
        throw "Source file not found: $filePath"
    }

    Write-Host "Adding: $relativePath"

    $source = Get-Content -Path $filePath -Raw

    [void]$content.AppendLine()
    [void]$content.AppendLine("// ===== $relativePath =====")
    [void]$content.AppendLine($source)
}

Set-Content `
    -Path $outputFile `
    -Value $content.ToString() `
    -Encoding UTF8

Write-Host ""
Write-Host "Build successful: $outputFile" -ForegroundColor Green
Write-Host "Load dist\EPLAN_Main.cs in EPLAN."
