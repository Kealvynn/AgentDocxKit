# Keep an independent, unsaved document open throughout the real Word tests.
$ErrorActionPreference = 'Stop'
$groups = & "$env:SystemRoot\System32\whoami.exe" /groups /fo csv /nh
if ($LASTEXITCODE -ne 0 -or $groups -match '"S-1-16-(0|4096)"') {
    throw 'Run strict Word checks in a normal interactive Windows session.'
}
$sentinel = New-Object -ComObject Word.Application
try {
    $sentinel.Visible = $false
    $sentinel.DisplayAlerts = 0
    $other = $sentinel.Documents.Add()
    $marker = [guid]::NewGuid().ToString()
    $other.Content.Text = $marker
    & $env:AGENTDOCXKIT_TEST_PYTHON -I tests/integration/word_roundtrip.py -v
    if ($LASTEXITCODE -ne 0) { throw 'Word integration failed' }
    if ($sentinel.Documents.Count -ne 1 -or $other.Content.Text.Trim() -ne $marker -or $other.Saved) {
        throw 'Independent Word document changed'
    }
}
finally {
    $sentinel.Quit([ref]0)
}
