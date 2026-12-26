param([string]$BaseUrl = '')

$ErrorActionPreference = 'Stop'
$Root = Split-Path -Parent $PSScriptRoot
$Version = (Get-Content (Join-Path $Root 'package.json') -Raw | ConvertFrom-Json).version
$Release = Join-Path $Root 'release'
$TempRoot = Join-Path ([IO.Path]::GetTempPath()) 'opencode'
$Stage = Join-Path $TempRoot ('gemini-excel-package-' + [Guid]::NewGuid().ToString('N'))

if ($BaseUrl) {
    $Parsed = $null
    if (-not [Uri]::TryCreate($BaseUrl, [UriKind]::Absolute, [ref]$Parsed) -or
        $Parsed.Scheme -ne 'https' -or $Parsed.UserInfo -or $Parsed.Query -or $Parsed.Fragment -or
        $Parsed.AbsolutePath -ne '/' -or $Parsed.IsLoopback) {
        throw 'Use the public HTTPS origin of your hosted app, with no path, credentials, query, or fragment.'
    }
    $BaseUrl = $Parsed.GetLeftPart([UriPartial]::Authority)
}

if (-not (Test-Path (Join-Path $Root 'dist/index.html'))) { throw 'Run npm run build before packaging.' }
New-Item -ItemType Directory -Force -Path $Release, $Stage | Out-Null

try {
    $App = Join-Path $Stage 'Gemini-Excel-Addin'
    New-Item -ItemType Directory -Path $App | Out-Null
    # Explicit allowlist: never copy .env, browser state, certificates, or node_modules.
    $Entries = @('dist', 'src', 'shared', 'server', 'functions', 'public', 'scripts', 'tests', 'distribution',
        'package.json', 'package-lock.json', 'tsconfig.json', 'vite.config.ts', 'index.html',
        'manifest.xml', '.env.example', '.gitignore', '.node-version', 'wrangler.jsonc', 'README.md', 'VERIFICATION.md')
    foreach ($Entry in $Entries) {
        Copy-Item -LiteralPath (Join-Path $Root $Entry) -Destination $App -Recurse
    }
    Copy-Item -Path (Join-Path $Root 'distribution/*') -Destination $App
    # Include license notices from the installed production dependency tree for the built interface.
    $Notices = Join-Path $App 'THIRD-PARTY-NOTICES.txt'
    'Third-party license notices for the built app. Source dependencies retain their own licenses after npm ci.' | Set-Content $Notices -Encoding UTF8
    Push-Location $Root
    try { $Packages = & npm.cmd ls --omit=dev --all --parseable 2>$null } finally { Pop-Location }
    foreach ($Package in ($Packages | Select-Object -Unique)) {
        if ($Package -eq $Root -or -not (Test-Path -LiteralPath $Package -PathType Container)) { continue }
        $Licenses = Get-ChildItem -LiteralPath $Package -File | Where-Object { $_.Name -match '^(LICENSE|LICENCE|COPYING|OFL)(\..*)?$' }
        foreach ($License in $Licenses) {
            $Name = $Package.Substring($Root.Length).Replace('\node_modules\', '/').TrimStart('/')
            Add-Content $Notices -Value "`r`n--- $Name / $($License.Name) ---`r`n" -Encoding UTF8
            Get-Content -LiteralPath $License.FullName -Raw | Add-Content $Notices -Encoding UTF8
        }
    }
    $Zip = Join-Path $Release "Gemini-Excel-Addin-$Version-local.zip"
    Compress-Archive -LiteralPath $App -DestinationPath $Zip -Force
    Write-Host "Local app bundle: $Zip"

    if ($BaseUrl) {
        $Friends = Join-Path $Stage 'Gemini-Excel-Friends'
        New-Item -ItemType Directory -Path $Friends | Out-Null
        $Manifest = (Get-Content (Join-Path $Root 'manifest.xml') -Raw).Replace('https://localhost:3000', $BaseUrl)
        $Manifest | Set-Content (Join-Path $Friends 'manifest.xml') -Encoding UTF8
        @"
# Add Gemini to Excel

Hosted app: $BaseUrl

## Excel on the web

1. Extract this ZIP.
2. Open a workbook in Excel on the web: https://office.com/
3. Choose Home > Add-ins > More Settings > Upload My Add-in (labels vary by Office version).
4. Select manifest.xml from this folder and upload it.
5. Choose Home > Gemini. In Settings, add your own Gemini API key.
6. Ask about the active sheet in the prompt box. Use its Whole sheet menu to share a Selection or No cells instead.

## Windows desktop Excel (including personal Microsoft accounts)

1. Create a permanent folder, such as Documents\Gemini-Excel-Catalog, and put the extracted manifest.xml inside.
2. Right-click the folder > Properties > Sharing > Share. Share with your own Windows account with Read/Write access.
3. Copy the Network Path Windows displays, for example \\YOUR-PC\Gemini-Excel-Catalog.
4. In Excel: File > Options > Trust Center > Trust Center Settings > Trusted Add-in Catalogs.
5. Paste the network path into Catalog Url, choose Add catalog, check Show in Menu, and click OK.
6. Close all Excel windows, then reopen Excel.
7. Choose Home > Add-ins > Advanced > Shared Folder, select Gemini for Excel, and click Add. Some versions use Insert > My Add-ins > Shared Folder.
8. Choose Home > Gemini and enter your Gemini API key in Settings.

Keep the folder in place. Use the network path, not a C:\ path or the hosted website address, for Catalog Url.
If Shared Folder is missing, check Show in Menu and restart Excel. If empty, check that the network path opens in File Explorer and contains manifest.xml, then Refresh the add-ins list.

You do not need Node.js or a local server. The app owner must keep the hosted app online.
This ZIP uses the Office XML manifest; upload the extracted XML, not the ZIP.
For organization deployment, your administrator can upload the XML through Microsoft 365 Integrated apps.
For desktop testing options, see https://learn.microsoft.com/office/dev/add-ins/testing/test-debug-office-add-ins
Shared-folder installation is a testing/sideloading route; general distribution uses Microsoft Marketplace.
No API key is included in this package.
"@ | Set-Content (Join-Path $Friends 'INSTALL.md') -Encoding UTF8
        $FriendsZip = Join-Path $Release "Gemini-Excel-Friends-$Version.zip"
        Compress-Archive -LiteralPath $Friends -DestinationPath $FriendsZip -Force
        Write-Host "Hosted friend package: $FriendsZip"
        Write-Host 'Manifest URLs were generated. Deployment and live host validation are separate steps.'
    }
} finally {
    Remove-Item -LiteralPath $Stage -Recurse -Force -ErrorAction SilentlyContinue
}
