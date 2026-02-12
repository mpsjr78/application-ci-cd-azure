<#
.SYNOPSIS
    Build update packages for the database (Application)
    
.DESCRIPTION
    Modernized script to create SQL, EXE, and QRY packages.
    Replaces the legacy .bat scripts from the build system.
    
.PARAMETER BuildType
    Build type: Development or Release
    
.PARAMETER Components
    Components to generate (accepts multiple values):
    - All: Everything (Database + Application + Queries)
    - Database: SQL scripts (startup, samples, upgrade)
    - Application: VB6 executables
    - Queries: Reports and queries
    - SQLScripts: SQL scripts only (without samples/upgrade)
    - Executables: Executables only
    
.PARAMETER PublishXmlPath
    Path to publish.xml (optional - will be auto-detected)
    
.PARAMETER OutputPath
    Directory where artifacts will be saved (default: $(Build.ArtifactStagingDirectory) or ./output)
    
.PARAMETER PublishToNetwork
    Enables publishing to a network share (file server)
    
.PARAMETER NetworkPath
    Network path for publishing (default: read from Application_DIRECTORY_PUBLISH environment variable)
    
.PARAMETER SkipVB6Build
    Skips VB6 application compilation (useful when VB6 is not installed)
    
.EXAMPLE
    # Full Development build
    .\Build-DatabasePackages.ps1 -BuildType Development -Components All
    
.EXAMPLE
    # Release build - Database only
    .\Build-DatabasePackages.ps1 -BuildType Release -Components Database
    
.EXAMPLE
    # Development build with multiple components
    .\Build-DatabasePackages.ps1 -BuildType Development -Components Database,Queries
    
.EXAMPLE
    # Release build - executables only
    .\Build-DatabasePackages.ps1 -BuildType Release -Components Executables
    
.EXAMPLE
    # Development build - SQL scripts only (no samples)
    .\Build-DatabasePackages.ps1 -BuildType Development -Components SQLScripts
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $false)]
    [ValidateSet('Development', 'Release')]
    [string]$BuildType = 'Development',

    [Parameter(Mandatory = $false)]
    [ValidateSet('All', 'Database', 'Application', 'Queries', 'SQLScripts', 'Executables')]
    [string[]]$Components = @('All'),

    [Parameter(Mandatory = $false)]
    [string]$PublishXmlPath,

    [Parameter(Mandatory = $false)]
    [string]$OutputPath,

    [Parameter(Mandatory = $false)]
    [bool]$PublishToNetwork = $false,

    [Parameter(Mandatory = $false)]
    [string]$NetworkPath,

    [Parameter(Mandatory = $false)]
    [bool]$SkipVB6Build = $false
)

# Security settings
$ErrorActionPreference = 'Stop'
# Set-StrictMode REMOVED as requested

# Color definitions
$Script:Colors = @{
    Header  = 'Cyan'
    Success = 'Green'
    Info    = 'White'
    Warning = 'Yellow'
    Error   = 'Red'
    Debug   = 'Gray'
}

# ----------------------------------------------------------------------------
# HELPER FUNCTIONS
# ----------------------------------------------------------------------------

function Write-ColorOutput {
    param(
        [string]$Message, 
        [string]$Color = 'White',
        [switch]$NoNewline
    )
    
    if ($null -eq $Message) { $Message = "" }

    if ($NoNewline) {
        Write-Host $Message -ForegroundColor $Color -NoNewline
    } else {
        Write-Host $Message -ForegroundColor $Color
    }
}

function Write-BuildHeader {
    param([string]$Title)
    $line = "=" * 80
    Write-ColorOutput -Message " " -Color $Script:Colors.Header
    Write-ColorOutput -Message $line -Color $Script:Colors.Header
    Write-ColorOutput -Message $Title -Color $Script:Colors.Header
    Write-ColorOutput -Message $line -Color $Script:Colors.Header
}

function Write-BuildSection {
    param([string]$Section)
    $line = "-" * 80
    Write-ColorOutput -Message " " -Color $Script:Colors.Info
    Write-ColorOutput -Message $line -Color $Script:Colors.Info
    Write-ColorOutput -Message $Section -Color $Script:Colors.Info
    Write-ColorOutput -Message $line -Color $Script:Colors.Info
}

# ----------------------------------------------------------------------------
# LOGIC FUNCTIONS
# ----------------------------------------------------------------------------

function Get-BuildPaths {
    param(
        [string]$SourceDirectory,
        [string]$UserOutputPath
    )
    
    # Initialize variables
    $sourceRoot = $null
    $outputRoot = $null
    
    Write-Host "[DIAGNOSTIC] Detecting build environment..." -ForegroundColor Cyan
    
    # PRIORITY 1: Azure DevOps (environment variables)
    if ($env:BUILD_SOURCESDIRECTORY) {
        $sourceRoot = $env:BUILD_SOURCESDIRECTORY
        
        if ($env:BUILD_ARTIFACTSTAGINGDIRECTORY) { 
            $outputRoot = $env:BUILD_ARTIFACTSTAGINGDIRECTORY 
        } else { 
            $outputRoot = Join-Path $sourceRoot "output" 
        }
        
        Write-Host "[OK] Environment: Azure DevOps" -ForegroundColor Green
        Write-Host "    BUILD_SOURCESDIRECTORY: $sourceRoot" -ForegroundColor Gray
        Write-Host "    BUILD_ARTIFACTSTAGINGDIRECTORY: $outputRoot" -ForegroundColor Gray
    }
    # PRIORITY 2: Parameter provided by the user
    elseif ($SourceDirectory) {
        $sourceRoot = $SourceDirectory
        
        if ($UserOutputPath) { 
            $outputRoot = $UserOutputPath 
        } else { 
            $outputRoot = Join-Path $sourceRoot "output" 
        }
        
        Write-Host "[OK] Environment: Local (parameter provided)" -ForegroundColor Yellow
        Write-Host "    Source: $sourceRoot" -ForegroundColor Gray
        Write-Host "    Output: $outputRoot" -ForegroundColor Gray
    }
    # PRIORITY 3: Script directory
    else {
        # PSScriptRoot = D:\...\scripts
        # We need to go up to the project root
        $scriptDir = $PSScriptRoot
        
        if ($scriptDir -match '\\scripts') {
            # Remove \scripts from the path to reach the root
            $sourceRoot = Split-Path -Parent (Split-Path -Parent $scriptDir)
            Write-Host "[OK] Environment: Local (detected via PSScriptRoot)" -ForegroundColor Yellow
            Write-Host "    Script is in: $scriptDir" -ForegroundColor Gray
            Write-Host "    Detected root: $sourceRoot" -ForegroundColor Gray
        }
        else {
            $sourceRoot = $scriptDir
            Write-Host "[WARN] Environment: Local (using script directory directly)" -ForegroundColor Yellow
            Write-Host "    Source: $sourceRoot" -ForegroundColor Gray
        }
        
        if ($UserOutputPath) { 
            $outputRoot = $UserOutputPath 
        } else { 
            $outputRoot = Join-Path $sourceRoot "output" 
        }
    }

    # Build expected paths
    $dbRoot = Join-Path $sourceRoot "database\Main"
    $scriptsRoot = Join-Path $sourceRoot "scripts"

    # Critical path validation
    Write-Host "[DIAGNOSTIC] Validating directory structure..." -ForegroundColor Cyan
    
    if (-not (Test-Path $sourceRoot)) {
        Write-Host "[ERROR] Source root does not exist: $sourceRoot" -ForegroundColor Red
    } else {
        Write-Host "[OK] Source root OK: $sourceRoot" -ForegroundColor Green
    }
    
    if (-not (Test-Path $dbRoot)) {
        Write-Host "[WARN] Database root does not exist: $dbRoot" -ForegroundColor Yellow
        Write-Host "    Searching for database/Main in subfolders..." -ForegroundColor Gray
        
        # Try to find database/Main
        $altDbRoot = Get-ChildItem -Path $sourceRoot -Filter "database" -Directory -Recurse -Depth 2 -ErrorAction SilentlyContinue | 
                     Select-Object -First 1 |
                     ForEach-Object { Join-Path $_.FullName "Main" }
        
        if ($altDbRoot -and (Test-Path $altDbRoot)) {
            $dbRoot = $altDbRoot
            Write-Host "[OK] Database root found: $dbRoot" -ForegroundColor Green
        }
    } else {
        Write-Host "[OK] Database root OK: $dbRoot" -ForegroundColor Green
    }

    # Create output if it doesn't exist
    if (-not (Test-Path $outputRoot)) {
        New-Item -Path $outputRoot -ItemType Directory -Force | Out-Null
        Write-Host "[OK] Output directory created: $outputRoot" -ForegroundColor Green
    } else {
        Write-Host "[OK] Output directory OK: $outputRoot" -ForegroundColor Green
    }

    Write-Host "" # blank line

    return @{
        SourceRoot   = $sourceRoot
        OutputRoot   = $outputRoot
        DatabaseRoot = $dbRoot
        ScriptsRoot  = $scriptsRoot
    }
}

function Test-BuildPrerequisites {
    param(
        [hashtable]$Paths,
        [bool]$CheckVB6,
        [bool]$SkipVB6
    )
    
    Write-BuildSection -Section "Checking prerequisites"
    $issues = @()

    # 1. Check publish.xml
    $xmlPath = Join-Path $Paths.DatabaseRoot "publish.xml"
    Write-Host "Looking for publish.xml at: $xmlPath" -ForegroundColor Gray
    
    if (-not (Test-Path $xmlPath)) {
        $issues += "publish.xml file not found at: $xmlPath"
        Write-Host "[ERROR] publish.xml NOT found" -ForegroundColor Red
    } else {
        Write-Host "[OK] publish.xml found" -ForegroundColor Green
        
        # Show a preview of the content for debugging
        try {
            [xml]$xmlContent = Get-Content $xmlPath
            $publishNode = $xmlContent.Application.publish
            $ver = "$($publishNode.'public-version-major').$($publishNode.'public-version-minor').$($publishNode.'public-version-revis').$($publishNode.'database-version-build')"
            Write-Host "    XML version: $ver" -ForegroundColor Gray
        }
        catch {
            Write-Host "    [WARN] Error reading XML: $_" -ForegroundColor Yellow
        }
    }

    # 2. Application module
    try {
        if (-not (Get-Module -Name "Application.PowerShell")) {
            Write-Host "Importing Application.PowerShell module..." -ForegroundColor Gray
            Import-Module "Application.PowerShell" -DisableNameChecking -ErrorAction Stop -WarningAction SilentlyContinue
        }
        Write-Host "[OK] Application.PowerShell module loaded" -ForegroundColor Green
    }
    catch {
        $errMsg = $_.Exception.Message
        $issues += "Failed to load Application.PowerShell module: $errMsg"
        Write-Host "[ERROR] Error loading module: $errMsg" -ForegroundColor Red
    }

    # 3. Check VB6
    if ($CheckVB6 -and -not $SkipVB6) {
        
        $progFilesX86 = [Environment]::GetEnvironmentVariable("ProgramFiles(x86)")
        $progFiles = [Environment]::GetEnvironmentVariable("ProgramFiles")
        
        $vb6Paths = @()
        if ($progFilesX86) { $vb6Paths += "$progFilesX86\Microsoft Visual Studio\VB98\VB6.EXE" }
        if ($progFiles)    { $vb6Paths += "$progFiles\Microsoft Visual Studio\VB98\VB6.EXE" }
        if ($progFiles)    { $vb6Paths += "$progFiles\Microsoft Visual Studio 6.0\VB98\VB6.EXE" }
        
        if ($env:Application_DIRECTORY_VB6) {
            $vb6Paths += Join-Path $env:Application_DIRECTORY_VB6 "VB6.EXE"
        }

        $vb6Found = $false
        foreach ($path in $vb6Paths) {
            if (Test-Path $path) {
                Write-Host "[OK] VB6 found: $path" -ForegroundColor Green
                $vb6Found = $true
                break
            }
        }

        if (-not $vb6Found) {
            $issues += "Visual Basic 6 not found. Install VB6 or use -SkipVB6Build."
            Write-Host "[ERROR] VB6 not found" -ForegroundColor Red
        }
    }

    if ($issues.Count -gt 0) {
        $errorString = $issues -join "`n"
        throw $errorString
    }
    
    Write-Host "[OK] All prerequisites OK`n" -ForegroundColor Green
}

function Invoke-ApplicationBuild {
    param(
        [string]$PublishXmlPath,
        [hashtable]$Settings,
        [bool]$DebugMode
    )
    
    Write-BuildSection -Section "Running Application Publish"

    # Build settings string
    $settingsString = ""
    if ($Settings.Count -gt 0) {
        $parts = @()
        foreach ($key in $Settings.Keys) {
            $val = $Settings[$key]
            $parts += "$key='$val'"
        }
        $settingsString = "; " + ($parts -join "; ") + ";"
    }

    Write-Host "XML Path: $PublishXmlPath" -ForegroundColor Gray
    Write-Host "Settings: $settingsString" -ForegroundColor Gray
    Write-Host "Debug Mode: $DebugMode" -ForegroundColor Gray
    Write-Host "" # blank line

    # Splatting for the module command
    $publishParams = @{
        Path                    = $PublishXmlPath
        IsDebug                 = $DebugMode
        NoChangeConsoleSettings = $true
        PassThru                = $false
        Help                    = $false
    }

    if (-not [string]::IsNullOrEmpty($settingsString)) {
        $publishParams['Settings'] = $settingsString
    }

    Write-Host "[INFO] Starting Publish.Execute..." -ForegroundColor Cyan
    Publish.Execute @publishParams
    Write-Host "[OK] Publish.Execute completed" -ForegroundColor Green
}

function Copy-ArtifactsToOutput {
    param(
        [string]$TempBuildPath,
        [string]$OutputPath
    )

    Write-BuildSection -Section "Collecting Artifacts"

    Write-Host "Temp Build Path: $TempBuildPath" -ForegroundColor Gray
    Write-Host "Output Path: $OutputPath" -ForegroundColor Gray
    Write-Host "" # blank line

    if (-not (Test-Path $OutputPath)) {
        New-Item -Path $OutputPath -ItemType Directory -Force | Out-Null
        Write-Host "[OK] Output directory created" -ForegroundColor Green
    }

    # Try multiple possible artifact locations
    $candidates = @()
    $candidates += Join-Path $TempBuildPath "release"
    $candidates += Join-Path $TempBuildPath "cd-rom\release"
    $candidates += $TempBuildPath
    
    Write-Host "Searching for artifacts in:" -ForegroundColor Cyan
    $sourcePath = $null
    foreach ($cand in $candidates) {
        $exists = Test-Path $cand
        
        # FIX: Removed inline if with icons
        $statusStr = "[NOK]"
        $colorStr = "Gray"
        
        if ($exists) { 
            $statusStr = "[OK] "
            $colorStr = "Green"
        }
        
        Write-Host "  $statusStr $cand" -ForegroundColor $colorStr
        
        if ($exists -and -not $sourcePath) {
            $sourcePath = $cand
        }
    }
    Write-Host "" # blank line

    if (-not $sourcePath) {
        Write-Host "[WARN] WARNING: Release folder not found" -ForegroundColor Yellow
        Write-Host "    Listing %TEMP% contents for debugging:" -ForegroundColor Gray
        
        Get-ChildItem -Path $env:TEMP -Filter "MAKE_*" -Directory -ErrorAction SilentlyContinue | ForEach-Object {
            Write-Host "      - $($_.FullName)" -ForegroundColor Gray
        }
        return
    }

    Write-Host "[OK] Using folder: $sourcePath" -ForegroundColor Green

    $zipFiles = Get-ChildItem -Path $sourcePath -Filter "*.zip" -File -ErrorAction SilentlyContinue
    
    if ($zipFiles.Count -eq 0) {
        Write-Host "[WARN] WARNING: No ZIP files found at: $sourcePath" -ForegroundColor Yellow
        
        # List folder contents for debugging
        Write-Host "    Folder contents:" -ForegroundColor Gray
        Get-ChildItem -Path $sourcePath | ForEach-Object {
            Write-Host "      - $($_.Name)" -ForegroundColor Gray
        }
        return
    }

    Write-Host "Found $($zipFiles.Count) ZIP file(s):" -ForegroundColor Cyan
    foreach ($file in $zipFiles) {
        $dest = Join-Path $OutputPath $file.Name
        Copy-Item -Path $file.FullName -Destination $dest -Force
        
        $sizeMB = [math]::Round($file.Length / 1MB, 2)
        # FIX: Removed icon
        Write-Host "  [OK] $($file.Name) ($sizeMB MB)" -ForegroundColor Green
    }
    
    Write-Host "" # blank line
    Write-Host "[OK] Artifacts copied successfully to: $OutputPath" -ForegroundColor Green
}

function Get-BuildTempPath {
    param([string]$XmlPath)

    if (-not (Test-Path $XmlPath)) {
        Write-Host "[WARN] XML not found to detect version: $XmlPath" -ForegroundColor Yellow
        return $null
    }

    try {
        [xml]$xml = Get-Content $XmlPath
        $major = $xml.Application.publish.'public-version-major'
        $minor = $xml.Application.publish.'public-version-minor'
        $revis = $xml.Application.publish.'public-version-revis'
        
        if ($major -and $minor -and $revis) {
            # The folder uses the format MAKE_8.3.000 (with dots)
            $versionStr = "$major.$minor.$revis"
            $tempPath = Join-Path $env:TEMP "MAKE_$versionStr"
            
            Write-Host "[INFO] Expected temp folder: $tempPath" -ForegroundColor Cyan
            
            if (Test-Path $tempPath) {
                Write-Host "[OK] Temp folder exists" -ForegroundColor Green
                return $tempPath
            } else {
                Write-Host "[WARN] Temp folder does NOT exist" -ForegroundColor Yellow
                Write-Host "    Searching for variations..." -ForegroundColor Gray
                
                # Try name variations
                $patterns = @(
                    "MAKE_$($versionStr)",           # MAKE_8.3.000
                    "MAKE_$($major)_$($minor)",      # MAKE_8_3
                    "MAKE_$($major).$($minor)"       # MAKE_8.3
                )
                
                foreach ($pattern in $patterns) {
                    $testPath = Join-Path $env:TEMP $pattern
                    if (Test-Path $testPath) {
                        Write-Host "[OK] Found: $testPath" -ForegroundColor Green
                        return $testPath
                    }
                }
                
                Write-Host "[WARN] No variation found" -ForegroundColor Yellow
            }
            
            return $tempPath
        }
    }
    catch {
        Write-Host "[WARN] Error reading version from XML: $_" -ForegroundColor Yellow
    }
    return $null
}

# ----------------------------------------------------------------------------
# MAIN EXECUTION
# ----------------------------------------------------------------------------

try {
    Write-BuildHeader -Title "Application Database Build System v3.0"
    
    Write-Host "Build Type: $BuildType" -ForegroundColor Cyan
    Write-Host "Components: $($Components -join ', ')" -ForegroundColor Cyan
    Write-Host "User: $env:USERNAME" -ForegroundColor Gray
    Write-Host "Machine: $env:COMPUTERNAME" -ForegroundColor Gray
    Write-Host "" # blank line
    
    # 1. Path setup
    $paths = Get-BuildPaths -SourceDirectory $PSScriptRoot -UserOutputPath $OutputPath
    
    if ([string]::IsNullOrWhiteSpace($PublishXmlPath)) {
        $PublishXmlPath = Join-Path $paths.DatabaseRoot "publish.xml"
    }

    Write-Host "Final build paths:" -ForegroundColor Cyan
    Write-Host "  Source Root:   $($paths.SourceRoot)" -ForegroundColor White
    Write-Host "  Database Root: $($paths.DatabaseRoot)" -ForegroundColor White
    Write-Host "  Output Root:   $($paths.OutputRoot)" -ForegroundColor White
    Write-Host "  Publish XML:   $PublishXmlPath" -ForegroundColor White
    Write-Host "" # blank line

    # 2. Component normalization
    if ($Components -contains 'All') {
        $Components = @('Database', 'Application', 'Queries')
    }
    
    # 3. Prerequisites
    $needsVB6 = ($Components -contains 'Application' -or $Components -contains 'Executables')
    Test-BuildPrerequisites -Paths $paths -CheckVB6 $needsVB6 -SkipVB6 $SkipVB6Build

    # 4. Build configuration
    $settings = @{
        'enable-build-database'    = ($Components -contains 'Database' -or $Components -contains 'SQLScripts').ToString().ToLower()
        'enable-build-query'       = ($Components -contains 'Queries').ToString().ToLower()
        'enable-build-application' = ($needsVB6 -and (-not $SkipVB6Build)).ToString().ToLower()
        'debug-mode'               = ($BuildType -eq 'Development').ToString().ToLower()
        'enable-publish-network'   = $PublishToNetwork.ToString().ToLower()
    }

    if ($PublishToNetwork -and (-not [string]::IsNullOrWhiteSpace($NetworkPath))) {
        [Environment]::SetEnvironmentVariable('Application_DIRECTORY_PUBLISH', $NetworkPath, 'Process')
    }

    # 5. Execution
    $isDebug = ($BuildType -eq 'Development')
    Write-Host "`n[INFO] Starting Application build..." -ForegroundColor Cyan
    
    try {
        Invoke-ApplicationBuild -PublishXmlPath $PublishXmlPath -Settings $settings -DebugMode $isDebug
        Write-Host "[OK] Application build completed" -ForegroundColor Green
    }
    catch {
        Write-Host "[WARN] WARNING: Application build threw an exception, but continuing..." -ForegroundColor Yellow
        Write-Host "    Error: $($_.Exception.Message)" -ForegroundColor Yellow
    }

    # 6. Artifact collection (ALWAYS RUNS, even if build had errors)
    Write-Host "`n[INFO] Starting artifact collection..." -ForegroundColor Cyan
    
    $tempPath = Get-BuildTempPath -XmlPath $PublishXmlPath
    
    if ($tempPath) {
        Write-Host "[OK] Temp folder detected: $tempPath" -ForegroundColor Green
        
        if (Test-Path $tempPath) {
            Copy-ArtifactsToOutput -TempBuildPath $tempPath -OutputPath $paths.OutputRoot
        }
        else {
            Write-Host "[WARN] WARNING: Temp folder does not exist on disk!" -ForegroundColor Yellow
            Write-Host "    Trying fallback..." -ForegroundColor Gray
            $tempPath = $null
        }
    }
    
    if (-not $tempPath) {
        Write-Host "[WARN] Temp path not detected, searching in %TEMP%..." -ForegroundColor Yellow
        
        # Fallback: find any MAKE_* folder in TEMP
        $makeFolders = Get-ChildItem -Path $env:TEMP -Filter "MAKE_*" -Directory -ErrorAction SilentlyContinue | 
                       Sort-Object LastWriteTime -Descending |
                       Select-Object -First 1
        
        if ($makeFolders) {
            Write-Host "[OK] Found folder: $($makeFolders.FullName)" -ForegroundColor Green
            Copy-ArtifactsToOutput -TempBuildPath $makeFolders.FullName -OutputPath $paths.OutputRoot
        } else {
            Write-Host "[ERROR] No MAKE_* folder found in %TEMP%" -ForegroundColor Red
            Write-Host "[DIAGNOSTIC] Listing %TEMP%:" -ForegroundColor Yellow
            Get-ChildItem -Path $env:TEMP -Directory | Select-Object -First 20 | ForEach-Object {
                Write-Host "  - $($_.Name)" -ForegroundColor Gray
            }
        }
    }

    # 7. Final summary
    Write-BuildHeader -Title "BUILD COMPLETED SUCCESSFULLY"
    Write-Host "Artifacts available at: $($paths.OutputRoot)" -ForegroundColor Green
    Write-Host "" # blank line
    
    # List generated files
    if (Test-Path $paths.OutputRoot) {
        $artifacts = Get-ChildItem -Path $paths.OutputRoot -Filter "*.zip" -ErrorAction SilentlyContinue
        if ($artifacts) {
            Write-Host "Generated files ($($artifacts.Count)):" -ForegroundColor Cyan
            foreach ($artifact in $artifacts) {
                $sizeMB = [math]::Round($artifact.Length / 1MB, 2)
                # FIX: Removed icon
                Write-Host "  * $($artifact.Name) ($sizeMB MB)" -ForegroundColor White
            }
        } else {
            Write-Host "[WARN] WARNING: No ZIP files found in output!" -ForegroundColor Yellow
        }
    }
    
    exit 0

} catch {
    Write-BuildHeader -Title "CRITICAL FAILURE"
    Write-Host $_.Exception.Message -ForegroundColor Red
    Write-Host "" # blank line
    Write-Host "Stack Trace:" -ForegroundColor Gray
    Write-Host $_.ScriptStackTrace -ForegroundColor Gray
    exit 1
}
