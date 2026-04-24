# Run once to create the GitHub repo and push code.
# Usage: .\create_repo.ps1 -Pat "ghp_yourtoken"
param([Parameter(Mandatory)][string]$Pat)

$repo   = "partners-commissions"
$apiHdr = @{
    Authorization = "Bearer $Pat"
    Accept        = "application/vnd.github+json"
    "X-GitHub-Api-Version" = "2022-11-28"
}

# 1. Get authenticated username
$me = (Invoke-RestMethod -Uri "https://api.github.com/user" -Headers $apiHdr).login
Write-Host "GitHub user: $me"

# 2. Create public repo
try {
    Invoke-RestMethod -Method Post -Uri "https://api.github.com/user/repos" -Headers $apiHdr `
        -Body (@{ name = $repo; private = $false; description = "Daily QBO→Sheets sync for Partners Commissions" } | ConvertTo-Json) | Out-Null
    Write-Host "Repo created: https://github.com/$me/$repo"
} catch {
    Write-Host "Repo may already exist, continuing..."
}

# 3. Init git and push
Set-Location $PSScriptRoot
git init -b main
git remote remove origin 2>$null
git remote add origin "https://$Pat@github.com/$me/$repo.git"
git add .
git commit -m "Initial commit: QBO Partners Commissions sync"
git push -u origin main --force

Write-Host ""
Write-Host "Done! Now add these secrets at:"
Write-Host "https://github.com/$me/$repo/settings/secrets/actions"
Write-Host "  QBO_CLIENT_ID, QBO_CLIENT_SECRET, QBO_REFRESH_TOKEN, QBO_REALM_ID"
Write-Host "  GOOGLE_SERVICE_ACCOUNT_JSON, GH_PAT"
