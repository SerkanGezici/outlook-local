#Requires -Version 5.1
<#
  Build the Claude Desktop extension: dist\outlook-local-<version>.mcpb
  Needs Node.js (npx). Run from anywhere: powershell -File tools\build-mcpb.ps1
#>
$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent $PSScriptRoot
$plugin = Join-Path $repo 'plugins\outlook-local'
$manifestPath = Join-Path $repo 'mcpb\manifest.json'
$version = (Get-Content -Raw $manifestPath | ConvertFrom-Json).version
$pluginVersion = (Get-Content -Raw (Join-Path $plugin '.claude-plugin\plugin.json') | ConvertFrom-Json).version
if ($version -ne $pluginVersion) { throw "mcpb\manifest.json version $version differs from plugin.json $pluginVersion" }

$build = Join-Path $repo 'build\mcpb'
$dist = Join-Path $repo 'dist'
if (Test-Path $build) { Remove-Item -Recurse -Force $build }
$null = New-Item -ItemType Directory -Force -Path (Join-Path $build 'server'), $dist

Copy-Item $manifestPath $build
Copy-Item (Join-Path $plugin 'server\outlook-mcp.ps1') (Join-Path $build 'server')
Copy-Item (Join-Path $repo 'mcpb\icon.png') $build
Copy-Item (Join-Path $repo 'LICENSE') $build

$out = Join-Path $dist "outlook-local-$version.mcpb"
& npx -y '@anthropic-ai/mcpb@2.1.2' validate (Join-Path $build 'manifest.json')
if ($LASTEXITCODE) { throw "mcpb validate failed" }
& npx -y '@anthropic-ai/mcpb@2.1.2' pack $build $out
if ($LASTEXITCODE) { throw "mcpb pack failed" }
"built $out"
