# Sindhudurg full pipeline (scrape -> fresh-profile retries -> checkpoint
# promotion -> merge -> filtered_out recovery -> combined master).
# Reuses the tested Yavatmal/Beed/Buldhana queue with a single district.
#
#   .\run_sindhudurg_queue.ps1                 # 4 workers, tag 20261210
#   .\run_sindhudurg_queue.ps1 -Workers 3      # share the Wi-Fi
#   .\run_sindhudurg_queue.ps1 -DryRun         # show the plan only
#   .\run_sindhudurg_queue.ps1 -RunTag 20261210 -RetryRounds 2

param(
    [int]$Workers = 4,
    [string]$RunTag = '20261210',
    [int]$RetryRounds = 2,
    [switch]$SkipPost,
    [switch]$DryRun
)

$queue = Join-Path $PSScriptRoot 'run_yavatmal_beed_buldhana.ps1'
$params = @{
    Districts   = @('sindhudurg')
    Workers     = $Workers
    RunTag      = $RunTag
    RetryRounds = $RetryRounds
}
if ($SkipPost) { $params['SkipPost'] = $true }
if ($DryRun) { $params['DryRun'] = $true }

& $queue @params
if ($null -ne $LASTEXITCODE) { exit $LASTEXITCODE }
exit 0
