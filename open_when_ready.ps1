param(
    [Parameter(Mandatory = $true)]
    [string]$Url
)

for ($i = 0; $i -lt 120; $i++) {
    try {
        $r = Invoke-RestMethod -Uri "$Url/api/health" -TimeoutSec 2
        if ($r.status -eq "ok") {
            Start-Process $Url
            break
        }
    } catch {}
    Start-Sleep -Milliseconds 500
}
