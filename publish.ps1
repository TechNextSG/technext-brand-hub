# Publish the TechNext Brand Hub to GitHub Pages.
#
# The hub is fully self-contained — every asset it references lives inside this
# folder — so publishing is a straight copy-and-push with no path rewriting.
# That means the copy on this Shared Drive and the hosted copy are identical.
#
# Run:  powershell -NoProfile -ExecutionPolicy Bypass -File "<this file>"
# Live: https://technextsg.github.io/technext-brand-hub/

$ErrorActionPreference = 'Stop'

$hub = "G:\Shared drives\Marketing\00. TechNext Folder\04. TechNext Branding\Brand Hub"
# Stage on LOCAL disk — Drive sync mangles binaries mid-push.
$out = "$env:LOCALAPPDATA\Temp\technext-brand-hub-publish"

Write-Host "1/3 staging to $out"
New-Item -ItemType Directory -Force -Path $out | Out-Null
Copy-Item "$hub\*" $out -Recurse -Force

# Verify every file copied byte-for-byte before publishing.
$bad = 0
Get-ChildItem $hub -Recurse -File | ForEach-Object {
  $rel = $_.FullName.Substring($hub.Length + 1)
  $dst = Join-Path $out $rel
  if (-not (Test-Path -LiteralPath $dst)) { Write-Host "    MISSING  $rel"; $bad++ }
  else {
    $a = (Get-FileHash -LiteralPath $_.FullName -Algorithm MD5).Hash
    $b = (Get-FileHash -LiteralPath $dst -Algorithm MD5).Hash
    if ($a -ne $b) { Write-Host "    MISMATCH $rel"; $bad++ }
  }
}
if ($bad -gt 0) { throw "$bad file(s) failed to copy cleanly. Not publishing." }
Write-Host "    all files verified byte-identical"

Write-Host "2/3 committing"
Push-Location $out
if (-not (Test-Path "$out\.git")) {
  git init -q
  git remote add origin "https://github.com/TechNextSG/technext-brand-hub.git"
}
git config user.name  "technextmarketing"
git config user.email "hello@technext.asia"
"Thumbs.db`ndesktop.ini`n.DS_Store" | Set-Content "$out\.gitignore" -Encoding ascii
git add -A
git -c commit.gpgsign=false commit -q -m "Update TechNext Brand Hub" 2>&1 | Out-Null

Write-Host "3/3 pushing"
git branch -M master 2>&1 | Out-Null
git push -q -u origin master --force 2>&1 | Out-Null
Pop-Location

Write-Host ""
Write-Host "Done. Pages rebuilds in about a minute:"
Write-Host "  https://technextsg.github.io/technext-brand-hub/"
