<#
.SYNOPSIS
    Automated All-in-One Setup Script for ARCH AI Engineering Stack.
.DESCRIPTION
    Installs uv, graphifyy, ponytail plugin, sickn33 agentic-awesome-skills catalog,
    Matt Pocock engineering skills, and initializes graphify knowledge graphs.
#>

[CmdletBinding()]
param()

$ErrorActionPreference = "Stop"

Write-Host ">>> Starting ARCH Environment Bootstrap..." -ForegroundColor Cyan

# Step 1: Ensure User and Machine PATH are active in current session
$dirsToAdd = @(
    "C:\Program Files\Git\cmd",
    "C:\Program Files\nodejs",
    "C:\Users\USER\AppData\Local\Programs\Python\Python312",
    "C:\Users\USER\AppData\Local\Programs\Python\Python312\Scripts",
    "C:\Users\USER\AppData\Local\agy\bin",
    "$env:USERPROFILE\.local\bin"
)

$userPath = [Environment]::GetEnvironmentVariable("Path", "User")
$machinePath = [Environment]::GetEnvironmentVariable("Path", "Machine")

$newItems = @()
foreach ($d in $dirsToAdd) {
    if (Test-Path $d) {
        if ($userPath -notlike "*$d*" -and $machinePath -notlike "*$d*") {
            $newItems += $d
        }
    }
}
if ($newItems.Count -gt 0) {
    $updatedUserPath = if ([string]::IsNullOrWhiteSpace($userPath)) { ($newItems -join ";") } else { "$userPath;" + ($newItems -join ";") }
    [Environment]::SetEnvironmentVariable("Path", $updatedUserPath, "User")
}

$env:Path = [System.Environment]::GetEnvironmentVariable("Path","Machine") + ";" + [System.Environment]::GetEnvironmentVariable("Path","User")
foreach ($d in $dirsToAdd) {
    if ((Test-Path $d) -and ($env:Path -notlike "*$d*")) {
        $env:Path += ";$d"
    }
}

# Step 2: Ensure uv is installed
if (!(Get-Command uv -ErrorAction SilentlyContinue)) {
    Write-Host "Installing Astral uv..." -ForegroundColor Yellow
    powershell -ExecutionPolicy ByPass -c "irm https://astral.sh/uv/install.ps1 | iex"
    $env:Path = [System.Environment]::GetEnvironmentVariable("Path","Machine") + ";" + [System.Environment]::GetEnvironmentVariable("Path","User")
}

# Step 3: Install Graphify with dependencies via uv
Write-Host "Installing Graphify with PDF and Gemini extras..." -ForegroundColor Yellow
uv tool install "graphifyy[gemini,pdf]" --upgrade

# Step 4: Install Ponytail Plugin
Write-Host "Installing Ponytail Plugin into Antigravity..." -ForegroundColor Yellow
agy plugin install https://github.com/DietrichGebert/ponytail

# Step 5: Install sickn33 Agentic Awesome Skills Catalog
$tempClonedRepo = "$env:TEMP\aas-clone"
$globalSkillsDir = "$env:USERPROFILE\.gemini\antigravity-cli\skills"

Write-Host "Fetching sickn33/agentic-awesome-skills..." -ForegroundColor Yellow
if (Test-Path $tempClonedRepo) { Remove-Item -Recurse -Force $tempClonedRepo }
git clone --depth 1 https://github.com/sickn33/agentic-awesome-skills.git $tempClonedRepo

if (!(Test-Path $globalSkillsDir)) {
    New-Item -ItemType Directory -Force -Path $globalSkillsDir | Out-Null
}
robocopy "$tempClonedRepo\skills" $globalSkillsDir /E /R:1 /W:1 /NFL /NDL /NP
Remove-Item -Recurse -Force $tempClonedRepo -ErrorAction SilentlyContinue

# Step 6: Install Matt Pocock Workspace Skills (.agents/skills)
$wsSkillsDir = Join-Path $PSScriptRoot ".agents\skills"
$tempPocockRepo = "$env:TEMP\pocock-clone"
Write-Host "Fetching Matt Pocock engineering skills into .agents/skills..." -ForegroundColor Yellow
if (Test-Path $tempPocockRepo) { Remove-Item -Recurse -Force $tempPocockRepo }
git clone --depth 1 https://github.com/mattpocock/skills.git $tempPocockRepo

if (!(Test-Path $wsSkillsDir)) {
    New-Item -ItemType Directory -Force -Path $wsSkillsDir | Out-Null
}
$pocockSkills = Get-ChildItem "$tempPocockRepo\skills" -Recurse -Filter "SKILL.md"
foreach ($s in $pocockSkills) {
    $dest = Join-Path $wsSkillsDir $s.Directory.Name
    if (!(Test-Path $dest)) { New-Item -ItemType Directory -Force -Path $dest | Out-Null }
    Copy-Item -Path "$($s.Directory.FullName)\*" -Destination $dest -Recurse -Force
}
Remove-Item -Recurse -Force $tempPocockRepo -ErrorAction SilentlyContinue

# Step 7: Initialize Graphify Hooks & Build Graph
if (Test-Path (Join-Path $PSScriptRoot "04-System")) {
    Write-Host "Initializing Graphify in ARCH Vault..." -ForegroundColor Yellow
    graphify antigravity install
    graphify . --code-only
    graphify cluster-only $PSScriptRoot
    graphify export html --graph (Join-Path $PSScriptRoot "graphify-out\graph.json")
}

Write-Host ">>> ARCH AI Engineering Stack Setup Complete!" -ForegroundColor Green
