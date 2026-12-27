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
    $start = [Diagnostics.ProcessStartInfo]::new($env:AGENTDOCXKIT_TEST_PYTHON, '-I tests/integration/word_roundtrip.py -v')
    $start.UseShellExecute = $false
    $start.WorkingDirectory = (Get-Location).Path
    $suite = [Diagnostics.Process]::Start($start)
    try {
        if (!$suite.WaitForExit(1080000)) {
            $suite.Kill()
            throw 'Word integration failed after 18 minutes'
        }
        if ($suite.ExitCode -ne 0) { throw 'Word integration failed' }
    }
    finally { $suite.Dispose() }
    # Ask Word for the actual Insert Cross-reference lists in the packaged single-report example.
    $sample = $sentinel.Documents.Open($env:ADK_XREF_SAMPLE, $false, $true, $false)
    try {
        foreach ($label in @('图', '表', '公式', '代码')) {
            $items = @($sample.GetCrossReferenceItems($label) | Where-Object { $_ })
            if ($items.Count -ne 1) { throw "Missing or duplicate caption: $label" }
        }
        if (@($sample.GetCrossReferenceItems(2)) -notcontains '公式1') { throw 'Missing equation bookmark' }
        if (!($sample.GetCrossReferenceItems(0) -match '^\[1\]\s+样本字段约定')) { throw 'Missing numbered reference' }
    }
    finally { $sample.Close(0) }
    if ($sentinel.Documents.Count -ne 1 -or $other.Content.Text.Trim() -ne $marker -or $other.Saved) {
        throw 'Independent Word document changed'
    }
}
finally {
    $sentinel.Quit([ref]0)
}
