$base = $PSScriptRoot
if (-not $base) { $base = "c:\SRIMATHI RADHARANI\SRI RADHA KRSNA\SATHYABAMA\android OS\apps creation\alumni\AUPA" }
$files = @(
    'index.html',
    'privacy.html',
    'app.js',
    'memories.js',
    'memories.css',
    'jobs.js',
    'jobs.css',
    'research-hub.js',
    'research-hub.css',
    'job-ace-micromatic-metallurgist.jpg',
    'job-hle-glascoat-walkin.jpg',
    'job-midhani-backlog-recruitment-2026.jpg',
    'job-ming-chi-phd-electrochemical-2026.jpg',
    'job-barc-oces-dgfs-recruitment-2027.jpg',
    'job-ttk-prestige-head-maintenance-hosur-2026.jpg',
    'job-ttk-prestige-shift-supervisor-hosur-2026.jpg',
    'job-tnpsc-combined-technical-2026.jpg',
    'memory-aupa-book-donation-velraj.jpg',
    'BARC SCIENTIST RECRUITMENT 2026.pdf',
    'universal-search.js',
    'universal-search.css',
    'style.css',
    'pwa.js',
    'sw.js',
    'manifest.json',
    'manifest.webmanifest',
    '_headers',
    '_redirects',
    'og-preview.png',
    'og-preview.jpg',
    'og-preview-square.png',
    'og-preview-square.jpg',
    'AUPA_Database_Google_Sheets_Refresh_Macro.js',
    'README.md',
    'CLOUDFLARE_DEPLOYMENT_GUIDE.md'
)

foreach ($f in $files) {
    $src = Join-Path $base $f
    if (Test-Path $src) {
        Copy-Item -Path $src -Destination (Join-Path $base 'dist') -Force
        Copy-Item -Path $src -Destination (Join-Path $base 'cloudflare-deployment') -Force
    }
}

$iconsSrc = Join-Path $base 'icons\*'
Copy-Item -Path $iconsSrc -Destination (Join-Path $base 'dist\icons') -Recurse -Force
Copy-Item -Path $iconsSrc -Destination (Join-Path $base 'cloudflare-deployment\icons') -Recurse -Force

# Clean up any offline .xlsx files (always use live Google Sheet in Google Drive)
Get-ChildItem -Path (Join-Path $base 'dist') -Filter "*.xlsx" -ErrorAction SilentlyContinue | Remove-Item -Force
Get-ChildItem -Path (Join-Path $base 'cloudflare-deployment') -Filter "*.xlsx" -ErrorAction SilentlyContinue | Remove-Item -Force

$zipPath = Join-Path $base 'cloudflare-deployment.zip'
if (Test-Path $zipPath) {
    Remove-Item $zipPath -Force
}
Compress-Archive -Path (Join-Path $base 'cloudflare-deployment\*') -DestinationPath $zipPath -Force
Write-Output "AUPA dist, cloudflare-deployment, and zip updated successfully!"
