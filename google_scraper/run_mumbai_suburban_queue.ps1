# Mumbai Suburban full pipeline (scrape -> fresh-profile retries -> checkpoint
# promotion -> merge -> filtered_out recovery -> combined master).
# Reuses the tested district queue with a single district.
#
#   .\run_mumbai_suburban_queue.ps1                 # 4 workers, tag 20261211
#   .\run_mumbai_suburban_queue.ps1 -Workers 3      # share the Wi-Fi
#   .\run_mumbai_suburban_queue.ps1 -DryRun         # show the plan only

param(
    [int]$Workers = 4,
    [string]$RunTag = '20261211',
    [int]$RetryRounds = 2,
    [switch]$SkipPost,
    [switch]$DryRun
)

$queue = Join-Path $PSScriptRoot 'run_yavatmal_beed_buldhana.ps1'
$params = @{
    Districts   = @('mumbai_suburban')
    Workers     = $Workers
    RunTag      = $RunTag
    RetryRounds = $RetryRounds
}
if ($SkipPost) { $params['SkipPost'] = $true }
if ($DryRun) { $params['DryRun'] = $true }

& $queue @params
if ($null -ne $LASTEXITCODE) { exit $LASTEXITCODE }
exit 0
