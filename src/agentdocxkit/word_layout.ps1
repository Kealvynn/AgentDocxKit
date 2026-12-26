$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)
$protocol = 2
function SendResult($result) {
    $result.protocol = $protocol
    $result.operation = $settings.operation
    $result | ConvertTo-Json -Compress -Depth 8
}

function RequireFields($type, $names) {
    foreach ($name in $names) {
        if ($settings.$name -isnot $type) { throw "Invalid or missing Word request field: $name" }
    }
}

try {
    $settings = $env:AGENTDOCXKIT_WORD_LAYOUT | ConvertFrom-Json
    RequireFields ([int]) @('protocol')
    RequireFields ([string]) @('operation','path')
    if ($settings.protocol -ne $protocol -or $settings.operation -cnotin @('refresh','audit')) {
        throw 'Unsupported Word protocol or operation'
    }
    if (!$settings.path.Trim() -or $settings.deadline -isnot [long] -or
        ($settings.timeout -isnot [decimal] -and $settings.timeout -isnot [double] -and $settings.timeout -isnot [int]) -or
        $settings.timeout -le 0) { throw 'Invalid Word path or deadline' }
    if ($settings.operation -eq 'audit') {
        RequireFields ([bool]) @('front_matter','page_numbers','blank_pages','table_splits','captions_same_page')
        RequireFields ([int]) @('paragraph_min_lines','paragraph_max_lines','section_max_pages',
            'min_pages','max_pages','sparse_page_max_words','sparse_page_max_paragraphs')
        RequireFields ([string]) @('section_heading','body_bookmark','source_pattern','code_table_style',
            'body_heading_pattern','front_entry_pattern','references_heading')
        RequireFields ([array]) @('heading_new_page_levels')
        foreach ($level in $settings.heading_new_page_levels) {
            if ($level -isnot [int] -or $level -notin (1..6)) { throw 'Invalid heading level' }
        }
    }
} catch {
    SendResult @{ status = 'error'; reason = $_.Exception.Message }
    exit 0
}
$word = $null
$doc = $null

function CheckDeadline {
    if ([DateTimeOffset]::UtcNow.ToUnixTimeMilliseconds() -ge $settings.deadline) {
        throw "Word operation timed out after $($settings.timeout) seconds."
    }
}

function PhysicalPage([int]$position) {
    $doc.Range($position, $position).Information(3)
}

function PageIssue($code, [int]$position) {
    $at = $doc.Range($position, $position)
    @{ code = $code; page = $at.Information(3); display_page = $at.Information(1);
       source = $sourceByPosition[$position]; severity = 'error' }
}

function HasContent($range) {
    ($range.Text -replace '[\s\x00-\x1f]', '') -ne '' -or $range.InlineShapes.Count
}

function HeadingEntry($paragraph, [int]$level, [bool]$toc) {
    $range = $paragraph.Range
    $at = $doc.Range($range.Start, $range.Start)
    @{ title = $range.Text.Trim(); number = $range.ListFormat.ListString; level = $level; toc = $toc;
       style = $paragraph.Style.NameLocal;
       start = $range.Start; page = $at.Information(3); display_page = $at.Information(1);
       source = $sourceByPosition[$range.Start] }
}

function UpdateFields($pattern) {
    $count = 0
    foreach ($field in $doc.Fields) {
        CheckDeadline
        if ($field.Code.Text -match $pattern) {
            if ($field.Locked -or $field.Update() -eq $false) {
                throw "Failed to refresh field: $($field.Code.Text.Trim())"
            }
            $count++
        }
    }
    return $count
}

# A low-integrity launcher can prevent Word from creating its working files.
$groups = & "$env:SystemRoot\System32\whoami.exe" /groups /fo csv /nh
if ($groups -match '"S-1-16-(0|4096)"') {
    SendResult @{ status = 'skipped'; reason = 'Low integrity process: run agentdocxkit from a normal user environment outside the restricted workspace. Word was not started.' }
    exit 0
}

try {
    $word = New-Object -ComObject Word.Application
}
catch {
    SendResult @{ status = 'skipped'; reason = $_.Exception.Message }
    exit 0
}

try {
    CheckDeadline
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $word.AutomationSecurity = 3
    $refresh = $settings.operation -eq 'refresh'
    $doc = $word.Documents.Open($settings.path, $false, !$refresh, $false)
    CheckDeadline
    if ($refresh) {
        if ($doc.ReadOnly) { throw 'The refresh copy is read-only.' }
        $sequences = UpdateFields '^\s*SEQ\s'
        CheckDeadline
        $doc.Repaginate()
        $updates = UpdateFields '^\s*(REF|PAGEREF)\s'
        foreach ($toc in $doc.TablesOfContents) { CheckDeadline; $toc.Update() }
        $previous = ''
        for ($pass = 0; $pass -lt 4; $pass++) {
            CheckDeadline
            $doc.Repaginate()
            $updates += UpdateFields '^\s*(REF|PAGEREF)\s'
            foreach ($toc in $doc.TablesOfContents) { CheckDeadline; $toc.UpdatePageNumbers() }
            CheckDeadline
            $doc.Repaginate()
            $signature = [string]$doc.ComputeStatistics(2) + ':' +
                (@($doc.TablesOfContents | ForEach-Object { $_.Range.Text }) -join '|')
            if ($signature -ceq $previous) { break }
            $previous = $signature
        }
        if ($pass -ge 4) { throw 'Word pagination did not stabilize after updating fields.' }
        CheckDeadline
        $doc.Save()
        CheckDeadline
        # Count the final fields once. The input may already have a populated TOC.
        $refs = $tocPages = $otherPages = 0
        $tocRanges = @(foreach ($toc in $doc.TablesOfContents) { $toc.Range })
        foreach ($field in $doc.Fields) {
            CheckDeadline
            $code = $field.Code
            if ($code.Text -notmatch '^\s*(REF|PAGEREF)\s') { continue }
            $isRef = $Matches[1] -eq 'REF'
            $inToc = $false
            foreach ($range in $tocRanges) {
                if ($code.InRange($range)) { $inToc = $true; break }
            }
            if ($isRef) {
                if (!$inToc) { $refs++ }
            }
            elseif ($inToc) { $tocPages++ }
            else { $otherPages++ }
        }
        SendResult @{ status = 'passed'; pages = $doc.ComputeStatistics(2); reference_fields = $refs;
           sequence_fields = $sequences; tables_of_contents = $doc.TablesOfContents.Count;
           toc_page_references = $tocPages; other_page_references = $otherPages;
           reference_updates = $updates; pagination_passes = $pass + 1 }
        return
    }
    CheckDeadline
    $doc.Repaginate()
    $content = $doc.Content
    $doc.Bookmarks.ShowHidden = $true
    $bodyStart = $content.Start
    if ($doc.Bookmarks.Exists($settings.body_bookmark)) {
        $bodyStart = $doc.Bookmarks.Item($settings.body_bookmark).Range.Start
    }
    elseif ($settings.front_matter -and $doc.Sections.Count -gt 1) {
        $frontSection = 1
        if ($doc.TablesOfContents.Count) {
            $at = $doc.TablesOfContents.Item(1).Range.Duplicate
            $at.Collapse(1)
            $frontSection = $at.Information(2)
        }
        if ($frontSection -lt $doc.Sections.Count) {
            $bodyStart = $doc.Sections.Item($frontSection + 1).Range.Start
        }
    }
    $body = $doc.Range($bodyStart, $content.End)
    $firstPage = PhysicalPage $body.Start
    $pageCount = $doc.ComputeStatistics(2)
    $issues = [Collections.Generic.List[object]]::new()
    $headings = [Collections.Generic.List[object]]::new()
    $sectionStarts = @(foreach ($section in $doc.Sections) {
        CheckDeadline
        PhysicalPage $section.Range.Start
    })
    $sections = [Collections.Generic.List[object]]::new()
    $paragraphsChecked = 0
    $tablesChecked = 0
    $captionsChecked = 0
    $currentHeading = ''
    $normalStyleName = $doc.Styles.Item(-1).NameLocal
    $sourceByPosition = @{}
    $sourceMarks = @{}
    foreach ($bookmark in $doc.Bookmarks) {
        CheckDeadline
        if ($bookmark.Name -match $settings.source_pattern) {
            $range = $bookmark.Range
            $sourceByPosition[$range.Start] = $bookmark.Name
            $sourceMarks[$bookmark.Name] = $range
        }
    }

    if ($settings.page_numbers) {
        # The first three pages exhaust the first/odd/even variants of a section.
        foreach ($section in $body.Sections) {
            CheckDeadline
            $start = [Math]::Max($bodyStart, $section.Range.Start)
            $page = PhysicalPage $start
            $last = PhysicalPage ([Math]::Max($start, $section.Range.End - 1))
            $number = $doc.Range($start, $start).Information(1)
            $setup = $section.PageSetup
            $seen = @{}
            for ($offset = 0; $offset -le [Math]::Min(2, $last - $page); $offset++) {
                $type = 1
                if (!$offset -and $setup.DifferentFirstPageHeaderFooter) { $type = 2 }
                elseif ($setup.OddAndEvenPagesHeaderFooter -and !(($number + $offset) % 2)) { $type = 3 }
                if ($seen[$type]) { continue }
                $seen[$type] = $true
                $footer = $section.Footers.Item($type)
                if (!$footer.Exists -or !($footer.Range.Fields | Where-Object { $_.Type -eq 33 })) {
                    $issues.Add(@{ code = 'WORD_PAGE_FIELD_MISSING'; page = $page + $offset;
                                   display_page = $number + $offset; section = $section.Index; footer_type = $type })
                }
            }
        }
    }

    if (($settings.min_pages -and $pageCount -lt $settings.min_pages) -or
        ($settings.max_pages -and $pageCount -gt $settings.max_pages)) {
        $issues.Add(@{ code = 'WORD_TOTAL_PAGES'; severity = 'error'; actual = $pageCount;
                       min = $settings.min_pages; max = $settings.max_pages })
    }

    foreach ($paragraph in $body.Paragraphs) {
        CheckDeadline
        $range = $paragraph.Range
        if ($range.Information(12)) { continue }
        $text = $range.Text.Trim()
        if (!$text) { continue }
        $level = [int]$paragraph.OutlineLevel
        $style = $paragraph.Style.NameLocal
        $tocHeading = $level -lt 10
        if ($style -match $settings.body_heading_pattern) { $level = [int]$Matches[1] }
        if ($style -eq $settings.references_heading) { $level = 1 }
        if ($level -lt 10) {
            $currentHeading = $text
            $headings.Add((HeadingEntry $paragraph $level $tocHeading))
        }
        elseif (($settings.paragraph_min_lines -or $settings.paragraph_max_lines) -and
                $paragraph.Style.NameLocal -eq $normalStyleName -and
                !$range.InlineShapes.Count) {
            $paragraphsChecked++
            $lines = $range.ComputeStatistics(1)
            if (($settings.paragraph_min_lines -and $lines -lt $settings.paragraph_min_lines) -or
                ($settings.paragraph_max_lines -and $lines -gt $settings.paragraph_max_lines)) {
                $issue = PageIssue 'WORD_PARAGRAPH_LINES' $range.Start
                $issue.heading = $currentHeading
                $issue.actual = $lines
                $issue.excerpt = $text.Substring(0, [Math]::Min(120, $text.Length))
                $issues.Add($issue)
            }
        }
    }

    if ($settings.section_max_pages) {
        for ($index = 0; $index -lt $headings.Count; $index++) {
            CheckDeadline
            $heading = $headings[$index]
            if ($heading.title -cne $settings.section_heading) { continue }
            $end = $body.End - 1
            for ($next = $index + 1; $next -lt $headings.Count; $next++) {
                if ($headings[$next].level -le $heading.level) {
                    $end = $headings[$next].start - 1
                    break
                }
            }
            $endPage = PhysicalPage $end
            $pages = $endPage - $heading.page + 1
            $sections.Add(@{ title = $heading.title; page = $heading.page; end_page = $endPage; pages = $pages })
            if ($pages -gt $settings.section_max_pages) {
                $issue = PageIssue 'WORD_SECTION_PAGES' $heading.start
                $issue.heading = $heading.title
                $issue.actual = $pages
                $issues.Add($issue)
            }
        }
        if (!$sections.Count) {
            $issues.Add(@{ code = 'WORD_SECTION_MISSING'; heading = $settings.section_heading })
        }
    }

    if ($settings.table_splits) {
        foreach ($table in $body.Tables) {
            CheckDeadline
            if ($table.Style.NameLocal -eq $settings.code_table_style) { continue }
            $tablesChecked++
            $range = $table.Range
            $startPage = PhysicalPage $range.Start
            $endPage = PhysicalPage ([Math]::Max($range.Start, $range.End - 2))
            if ($startPage -ne $endPage) {
                $text = ($table.Cell(1, 1).Range.Text -replace '[\x00-\x1f]', ' ').Trim()
                $issue = PageIssue 'WORD_TABLE_SPLIT' $range.Start
                $issue.end_page = $endPage
                $issue.excerpt = $text.Substring(0, [Math]::Min(120, $text.Length))
                $issues.Add($issue)
            }
        }
    }

    $pageStarts = @{}
    if ($settings.blank_pages -or $settings.sparse_page_max_words -or $settings.heading_new_page_levels.Count) {
        for ($page = $firstPage; $page -le $pageCount; $page++) {
            CheckDeadline
            $pageStarts[$page] = $doc.GoTo(1, 1, $page).Start
        }
        $pageStarts[$pageCount+1] = $content.End
    }
    foreach ($heading in $headings) {
        CheckDeadline
        if ($settings.heading_new_page_levels -notcontains $heading.level) { continue }
        $start = [Math]::Max($body.Start, $pageStarts[$heading.page])
        if ($start -lt $heading.start -and (HasContent ($doc.Range($start, $heading.start)))) {
            $issue = PageIssue 'WORD_HEADING_NOT_PAGE_START' $heading.start
            $issue.heading = $heading.title
            $issue.level = $heading.level
            $issues.Add($issue)
        }
    }
    if ($settings.blank_pages -or $settings.sparse_page_max_words) {
        for ($page = $firstPage; $page -le $pageCount; $page++) {
            CheckDeadline
            $start = $pageStarts[$page]
            $end = $pageStarts[$page+1]
            $range = $doc.Range($start, [Math]::Max($start, $end))
            if (!(HasContent $range)) {
                if ($settings.blank_pages) {
                    $issue = PageIssue 'WORD_BLANK_PAGE' $start
                    $issue.page = $page
                    $issues.Add($issue)
                }
                continue
            }
            if ($settings.sparse_page_max_words) {
                $words = $range.ComputeStatistics(0)
                if ($words -gt $settings.sparse_page_max_words) { continue }
                $paras = @($range.Paragraphs | Where-Object {
                    $_.Style.NameLocal -eq $normalStyleName -and $_.Range.Text.Trim() -and !$_.Range.Information(12)
                })
                if ($paras.Count -le $settings.sparse_page_max_paragraphs) {
                    $issue = PageIssue 'WORD_SPARSE_PAGE' $start
                    $issue.severity = 'warning'
                    $issue.words = $words
                    $issue.paragraphs = $paras.Count
                    if (!$issue.source) {
                        $first = $sourceByPosition.Keys | Where-Object { $_ -ge $start -and $_ -lt $end } |
                            Sort-Object | Select-Object -First 1
                        if ($null -ne $first) { $issue.source = $sourceByPosition[$first] }
                    }
                    $issues.Add($issue)
                }
            }
        }
    }

    if ($settings.captions_same_page) {
        foreach ($name in $sourceMarks.Keys | Sort-Object) {
            CheckDeadline
            if ($name -notmatch '_[ft]$') { continue }
            $object = $sourceMarks[$name]
            $caption = $sourceMarks[($name -replace '_[ft]$', '_c')]
            if ($null -eq $caption) { continue }
            if ($name.EndsWith('_t') -and $object.Tables.Count) { $object = $object.Tables.Item(1).Range }
            $captionsChecked++
            $edge = if ($caption.Start -lt $object.Start) { $object.Start } else {
                [Math]::Max($object.Start, $object.End - 2)
            }
            $page = PhysicalPage $edge
            if ((PhysicalPage $caption.Start) -ne $page -or
                (PhysicalPage ([Math]::Max($caption.Start, $caption.End - 1))) -ne $page) {
                $issue = PageIssue 'WORD_CAPTION_SPLIT' $caption.Start
                $issue.source = $name
                $issue.object_page = $page
                $issue.excerpt = $caption.Text.Trim()
                $issues.Add($issue)
            }
        }
    }
    $frontHeadings = @()
    if ($settings.front_matter -and $body.Start -gt 0) {
        $frontHeadings = @($doc.Range(0, $body.Start).Paragraphs | ForEach-Object {
            CheckDeadline
            if ($_.Style.NameLocal -match $settings.front_entry_pattern) {
                HeadingEntry $_ ([int]$Matches[1]) $true
            }
        })
    }
    $tocEntries = @()
    foreach ($toc in $doc.TablesOfContents) {
        CheckDeadline
        $tocEntries += @($toc.Range.Paragraphs | ForEach-Object {
            CheckDeadline
            $line = $_.Range.Text.Trim()
            if ($line -match '^(.+)\t(\d+)$') {
                @{ text = ($Matches[1] -replace '\t',' ').Trim(); display_page = [int]$Matches[2] }
            }
        })
    }
    if ($doc.TablesOfContents.Count -and !$tocEntries.Count) {
        $issues.Add(@{ code = 'WORD_TOC_NOT_UPDATED' })
    }
    CheckDeadline
    SendResult @{ status = $(if (@($issues | Where-Object { $_.severity -ne 'warning' }).Count) { 'failed' } else { 'passed' });
       section_start_pages = $sectionStarts;
       pages = $pageCount; body_start_page = $firstPage; headings = @($headings.ToArray());
       front_headings = $frontHeadings; paragraphs_checked = $paragraphsChecked; tables_checked = $tablesChecked;
       captions_checked = $captionsChecked;
       sections = @($sections.ToArray()); toc_entries = $tocEntries; issues = @($issues.ToArray()) }
}
catch {
    SendResult @{ status = 'error'; reason = $_.Exception.Message }
}
finally {
    try { if ($null -ne $doc) { $doc.Close([ref]0) } }
    finally { $word.Quit([ref]0) }
}
