# Run with pwsh on Windows. Each view starts with a fresh read-only copy of the tracked edits.
$ErrorActionPreference = 'Stop'
$dir = New-Item -ItemType Directory -Path (Join-Path ([IO.Path]::GetTempPath()) ([guid]::NewGuid().ToString()))
$word = $null
try {
    node (Join-Path $PSScriptRoot '../tests/repeat_edit_matrix_tests.mjs') --word-dir $dir.FullName | Out-Null
    if ($LASTEXITCODE -ne 0) { throw 'Repeat edit fixture generation failed' }
    $fixtures = @(Get-ChildItem -LiteralPath $dir.FullName -Filter '*.json')
    if (!$fixtures.Count) { throw 'No fixtures generated' }
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    foreach ($fixture in $fixtures) {
        $views = Get-Content -Raw -LiteralPath $fixture.FullName | ConvertFrom-Json
        foreach ($view in 'accepted', 'rejected') {
            $label = "$($fixture.BaseName) $view"
            $expected = $views.$view
            $path = [IO.Path]::ChangeExtension($fixture.FullName, '.docx')
            $doc = $word.Documents.OpenNoRepairDialog($path, $false, $true, $false)
            try {
                if ($view -eq 'accepted') { $doc.Revisions.AcceptAll() } else { $doc.Revisions.RejectAll() }
                if ($doc.Revisions.Count -ne 0) { throw "$label has unresolved revisions" }
                if ($doc.Content.Text -cne (($expected.lines -join "`r") + "`r")) { throw "$label text mismatch: $($doc.Content.Text)" }
                for ($i = 0; $i -lt $expected.lines.Count; $i++) {
                    $range = $doc.Paragraphs.Item($i + 1).Range
                    $alignment = [int]($i -eq 1 -and $expected.center)
                    if ($range.ParagraphFormat.Alignment -ne $alignment) { throw "$label alignment mismatch at $i" }
                    $range.End--
                    foreach ($property in 'Bold', 'Italic') {
                        $part = $expected.$property
                        if (!$part -or $i -ne 1) {
                            if ($range.Font.$property -ne 0) { throw "$label unexpected $property at $i" }
                            continue
                        }
                        $start = $range.Text.IndexOf($part)
                        for ($j = 0; $j -lt $expected.lines[$i].Length; $j++) {
                            $wanted = $j -ge $start -and $j -lt ($start + $part.Length)
                            if ([bool]$range.Characters.Item($j + 1).Font.$property -ne $wanted) { throw "$label $property mismatch at $j" }
                        }
                    }
                }
            } finally { $doc.Close(0) }
        }
        Write-Output "PASS $($fixture.BaseName)"
    }
    Write-Output "PASS $($fixtures.Count) repeat edits in Word $($word.Version)"
} finally {
    if ($word) { $word.Quit(0) }
    Get-ChildItem -LiteralPath $dir.FullName -File | Remove-Item -Force
    Remove-Item -LiteralPath $dir.FullName
}
