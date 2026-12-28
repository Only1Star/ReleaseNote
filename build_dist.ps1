param(
    [switch]$SkipPublish
)

$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $root

[xml]$proj = Get-Content (Join-Path $root 'ReleaseNoteTool.csproj') -Encoding UTF8
$version = ($proj.Project.PropertyGroup | Where-Object { $_.Version } | Select-Object -First 1).Version
if (-not $version) { throw '无法从 ReleaseNoteTool.csproj 读取 <Version>' }
Write-Host "ReleaseNoteTool version: $version"

$publishDir = Join-Path $root 'publish\win-x64'
$distDir = Join-Path $root 'dist'
$appExe = Join-Path $publishDir 'ReleaseNoteTool.exe'

if (-not $SkipPublish) {
    if (Test-Path $publishDir) { Remove-Item -LiteralPath $publishDir -Recurse -Force }
    Write-Host 'Publishing self-contained single-file win-x64 app...'
    & dotnet publish (Join-Path $root 'ReleaseNoteTool.csproj') -c Release -r win-x64 --self-contained true `
        -p:PublishSingleFile=true `
        -p:IncludeNativeLibrariesForSelfExtract=true `
        -p:EnableCompressionInSingleFile=true `
        -p:DebugType=none `
        -p:DebugSymbols=false `
        -o $publishDir
    if ($LASTEXITCODE -ne 0) { throw 'dotnet publish 失败' }
}
if (-not (Test-Path $appExe)) { throw "找不到发布结果: $appExe" }
New-Item -ItemType Directory -Path $distDir -Force | Out-Null

# 生成便携/更新包（zip 根目录包含 ReleaseNoteTool.exe，可直接作为自动更新包）
$stage = Join-Path $root 'obj\dist-stage'
if (Test-Path $stage) { Remove-Item -LiteralPath $stage -Recurse -Force }
New-Item -ItemType Directory -Path $stage -Force | Out-Null
Copy-Item -LiteralPath $appExe -Destination $stage

$readmeText = @"
ReleaseNote 工具 v$version 使用说明
=====================================

1. 运行 ReleaseNoteTool.exe 即可启动，无需安装 .NET 运行时。
2. 首次使用请在“配置”页签填写/导入：
   - GoogleSheet 配置：下拉框选择当前使用的配置（本地保存多套配置，按 GoogleSheet ID 区分，每套可设置别名，可新增/编辑/删除）
   - Google 账号凭据：OAuth 用户凭据 JSON (authorized_user，包含 client_id/client_secret/refresh_token)
     点“从 Google 凭据 JSON 导入...”可导入 authorized_user JSON
   - Promotional Text / Description：在“iOS 本地化预览”页签编辑并保存到当前 GoogleSheet 配置
   - 软件更新：固定使用 GitHub Release 模式（仓库 Only1Star/ReleaseNote，不可更改），检查更新弹窗中可点击 Git 地址超链接
3. 在顶部填写版本号，点击“下载 GoogleSheet 并解析”，在“预览文本”/“iOS 本地化预览”页签核对内容。
4. 在“上传 iOS”页签填写 App Store Connect API 设置，查询版本并上传；无 API Key 时可使用“生成浏览器脚本(备用)”页签。
5. 所有账号/配置/下载数据保存在当前用户目录 %APPDATA%\ReleaseNoteTool，不写入程序目录。
   settings.json 中的 Google 凭据字段使用 Windows DPAPI 加密（仅当前 Windows 用户本机可解密），请勿外传。
"@
[System.IO.File]::WriteAllText((Join-Path $stage 'README.txt'), $readmeText, (New-Object System.Text.UTF8Encoding($true)))

$zipName = "ReleaseNoteTool-$version-win-x64.zip"
$zipPath = Join-Path $distDir $zipName
if (Test-Path $zipPath) { Remove-Item -LiteralPath $zipPath -Force }
Add-Type -AssemblyName System.IO.Compression.FileSystem
[System.IO.Compression.ZipFile]::CreateFromDirectory(
    $stage, $zipPath, [System.IO.Compression.CompressionLevel]::Optimal, $false)
Write-Host "Created: $zipPath"

# 生成安装程序版本信息
$genDir = Join-Path $root 'obj\installer'
New-Item -ItemType Directory -Path $genDir -Force | Out-Null
$buildInfo = Join-Path $genDir 'BuildInfo.cs'
$buildInfoText = @"
namespace ReleaseNoteToolSetup
{
    internal static class BuildInfo
    {
        public const string Version = "$version";
    }
}
"@
[System.IO.File]::WriteAllText($buildInfo, $buildInfoText, (New-Object System.Text.UTF8Encoding($false)))

# 用 .NET Framework 4.x 内置 csc 编译安装程序（Win10/11 自带 .NET Framework 4.8，安装程序体积小）
$csc = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
if (-not (Test-Path $csc)) { $csc = Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319\csc.exe' }
if (-not (Test-Path $csc)) { throw '未找到 .NET Framework 4.x 的 csc.exe' }

$setupExe = Join-Path $distDir "ReleaseNoteTool-Setup-$version.exe"
if (Test-Path $setupExe) { Remove-Item -LiteralPath $setupExe -Force }
$cscArgs = @(
    '/nologo',
    '/target:winexe',
    '/platform:anycpu',
    '/optimize+',
    '/codepage:65001',
    "/out:$setupExe",
    '/r:System.dll',
    '/r:System.Core.dll',
    '/r:System.Drawing.dll',
    '/r:System.Windows.Forms.dll',
    '/r:System.IO.Compression.dll',
    '/r:System.IO.Compression.FileSystem.dll',
    '/r:Microsoft.CSharp.dll',
    "/resource:$zipPath,ReleaseNoteTool.Setup.payload.zip",
    (Join-Path $root 'installer\Setup.cs'),
    $buildInfo
)
Write-Host 'Compiling installer...'
& $csc @cscArgs
if ($LASTEXITCODE -ne 0) { throw '安装程序编译失败' }

Write-Host ''
Write-Host 'Build completed:'
Get-ChildItem -LiteralPath $distDir | ForEach-Object {
    Write-Host ("  {0}  ({1:N2} MB)" -f $_.Name, ($_.Length / 1MB))
}