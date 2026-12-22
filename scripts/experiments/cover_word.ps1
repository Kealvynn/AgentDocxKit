param([Parameter(Mandatory)][string]$Directory)
$ErrorActionPreference='Stop'
$root=(Resolve-Path $Directory).Path
$word=New-Object -ComObject Word.Application
try {
    $word.Visible=$false
    $word.DisplayAlerts=0
    $word.AutomationSecurity=3
    "Word $($word.Version) build $($word.Build)"
    foreach ($case in 'base','full-source','full','drift','table-source','table','image-source','image','tight-source','tight','overflow-source','overflow') {
        $path=Join-Path $root "$case.docx"
        $final=Join-Path $root "$case-final.docx"
        if(Test-Path $final){throw 'Use fresh output'}
        $d=$word.Documents.Open($path,$false,$true,$false)
        try {
            $d.Repaginate()
            $null=$d.Fields.Update()
            foreach($toc in $d.TablesOfContents){$toc.Update()}
            $d.Repaginate()
            foreach($toc in $d.TablesOfContents){$toc.UpdatePageNumbers()}
            $d.SaveAs2($final,16)
        } finally {$d.Close(0)}
        $d=$word.Documents.Open($final,$false,$true,$false)
        try {
            $d.Repaginate()
            $starts=foreach($s in $d.Sections){
                $r=$s.Range.Duplicate
                $r.Collapse(1)
                $r.Information(3)
            }
            $pages=$d.ComputeStatistics(2)
            $body='-'
            if($d.Bookmarks.Exists('_ADKBodyStart')){
                $b=$d.Bookmarks.Item('_ADKBodyStart').Range
                $body="$($b.Information(3))/$($b.Information(1))"
            }
            "$case pages=$pages sections=$($starts -join ',') body=$body toc=$($d.TablesOfContents.Count) shapes=$($d.InlineShapes.Count)"
            if($case -eq 'full'){
                $cell=$d.Tables.Item(1).Cell(2,2).Range
                $cell.Text='Changed'
                if (!$d.Tables.Item(1).Cell(2,2).Range.Text.StartsWith('Changed')){throw 'edit failed'}
                $null=$d.Undo()
                if (!$d.Tables.Item(1).Cell(2,2).Range.Text.StartsWith('Sample 001')){throw 'undo failed'}
                'Cell edit and undo passed'
            }
            $offset=if($case -eq 'base'){0}elseif($case -eq 'overflow'){2}else{1}
            if($case.EndsWith('-source')){
                $wanted=if($case -eq 'overflow-source'){2}else{1}
                if($pages -ne $wanted){throw "$case source pagination"}
            }else{
                if($case -eq 'base'){$baselinePages=$pages}
                $section=if($offset){2}else{1}
                $start=$d.Sections.Item($section).Range.Start
                if($pages -ne $baselinePages+$offset -or $starts[$section-1] -ne 1+$offset -or $body -ne "$($offset+3)/1"){throw "$case pagination"}
                $facts=foreach($para in $d.Range($start,$d.Content.End).Paragraphs){
                    $q=$para.Range
                    $lines=$q.ComputeStatistics(1)
                    $q.Collapse(1)
                    "$($para.Range.Text)|$($para.Range.ListFormat.ListString)|$lines|$($q.Information(6))|$($q.Information(3)-$offset)"
                }
                if($case -eq 'base'){$expected=$facts}
                if(Compare-Object $expected $facts -SyncWindow 0){throw "$case report changed"}
                "Matched $($facts.Count) report paragraphs"
            }
            $d.ExportAsFixedFormat((Join-Path $root "$case.pdf"),17)
        } finally {$d.Close(0)}
    }
} finally {$word.Quit(0)}
