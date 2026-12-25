$ErrorActionPreference = 'Stop'
$coordinates = @(Get-Content build/runtime-coordinates.txt)
if (!$coordinates.Count) { throw 'No runtime dependencies to audit' }
$queries = @(foreach ($coordinate in $coordinates) {
    $group, $artifact, $version = $coordinate.Split(':')
    if (!$version) { throw "Missing version in $coordinate" }
    @{
        package = @{ ecosystem = 'Maven'; name = "${group}:$artifact" }
        version = $version
    }
})
$findings = 0
# Only send resolved Maven coordinates. Continue paginated queries until complete.
while ($queries.Count) {
    $body = @{ queries = $queries } | ConvertTo-Json -Depth 6 -Compress
    $response = Invoke-RestMethod -Method Post -Uri 'https://api.osv.dev/v1/querybatch' `
        -ContentType 'application/json' -Body $body -TimeoutSec 60 -MaximumRetryCount 2 -RetryIntervalSec 5
    if ($response.results.Count -ne $queries.Count) { throw 'Incomplete response from OSV' }
    $next = @()
    for ($i = 0; $i -lt $queries.Count; $i++) {
        $query = $queries[$i]
        $result = $response.results[$i]
        foreach ($vulnerability in $result.vulns) {
            Write-Host "::error::$($query.package.name):$($query.version) https://osv.dev/vulnerability/$($vulnerability.id)"
            $findings++
        }
        if ($result.next_page_token) {
            $query.page_token = $result.next_page_token
            $next += $query
        }
    }
    $queries = $next
}
Write-Host "OSV checked $($coordinates.Count) runtime dependencies, $findings findings"
if ($findings) { throw 'Runtime dependency audit failed' }
