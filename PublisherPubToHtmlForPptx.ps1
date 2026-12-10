# Downloaded this script? Unblock it first to avoid Windows security errors: right-click it, Properties, tick Unblock, OK. Or run: Unblock-File .\PublisherPubToHtmlForPptx.ps1
<#
Disclaimer: This script is provided "as is" with no warranty or guarantee of any kind.
    By using this script, you accept full responsibility for any consequences, including but not limited to data loss, system instability, or unintended results.
    Use at your own risk.

    To run:
   
    for current folder only
    .\PublisherPubToHtmlForPptx.ps1 -Filter "*.pub"
   
    for recursive folder processing
    .\PublisherPubToHtmlForPptx.ps1 -Filter "*.pub" -Recurse

    to rewrite the text layout files (<name>_text.json), which are otherwise kept
    .\PublisherPubToHtmlForPptx.ps1 -Filter "*.pub" -RefreshTextLayout

- scans each Publisher page for pbPicture and pbLinkedPicture shapes,
- recursively scans pbGroup shapes for pictures inside groups,
- exports only those individual picture objects as PNG files,
   does nothing—and does not treat it as an error—when a publication contains no pictures

Microsoft documents pbGroup = 6, pbLinkedPicture = 11, and pbPicture = 13, and Shape.GroupItems is the supported way to inspect shapes inside groups.
Shape.SaveAsPicture() saves a shape as an image, with the output format determined by the filename extension.

Change log - 2026-09-02:
- Added a scan of the publication's scratch area (Document.ScratchArea.Shapes). Pictures parked
  off the page on the pasteboard are not part of Page.Shapes or MasterPage.Shapes, so they were
  silently omitted before. They now export with the page label "scratch".
- Added optional support for pbOLEObject shape types via $INCLUDE_OLE_OBJECTS.
- Added scratch-area TEXT capture: any shape on the pasteboard carrying text (text boxes, and
  autoshapes/WordArt with text) is written to "<name>_scratch_text.txt" and, optionally, also
  rendered to PNG as "<name>_scratch_000_text_NNN.png". Scratch-area content never reaches the
  HTML export, so without this the text is lost. Toggles: $EXPORT_SCRATCH_TEXT and
  $EXPORT_SCRATCH_TEXT_PNG.
- Re-enabled the final "PNG image exports" summary block.

Change log - 2026-08-30:
- Added a separate SkipCounter/$pngSkipCount so PNGs that already existed on disk (and were
  not re-exported) are tallied as "Skipped" instead of being counted as "Successful" exports.
- Stopped incrementing the PNG FailCounter/$pngFailCount for errors that aren't actual
  SaveAsPicture() failures (per-shape inspection errors, group inspection errors, page/master
  page scan errors). Those still mark the file as having had a failure, but no longer inflate
  the PNG-specific failure count.
- Restored and updated the final "PNG image exports" summary block (previously commented out)
  to report Successful / Skipped / Failed counts that now reflect actual export attempts.

  source: www.david-e-young.com with the assistance of Mr. Claude 
#>
param
(
    [ValidateNotNullOrEmpty()]
    [string]
    $Filter,

    [switch]
    $Recurse,

    [switch]
    $RefreshTextLayout
)

if (-not $PSBoundParameters.ContainsKey('Filter')) {
    Write-Error "The -Filter parameter is required."
    exit 1
}

if (-not ($Filter -like "*.pub")) {
    Write-Error "The filter must specify .pub files (e.g., '*.pub' or 'file.pub')."
    exit 1
}

$app = $null

# ------------------------------------------------------------
# Publisher constants
# ------------------------------------------------------------

$HTML_FILTERED_FORMAT = 7

# PbShapeType
$PB_GROUP = 6
$PB_LINKED_PICTURE = 11
$PB_PICTURE = 13
$PB_OLE_OBJECT = 12

# PbWrapType: text runs around these on every side
$PB_WRAP_SQUARE = 1
$PB_WRAP_TIGHT = 2

# Pasted/embedded artwork sometimes lands as an OLE object rather than a true
# picture shape. Set this to $true to attempt SaveAsPicture() on those as well.
$INCLUDE_OLE_OBJECTS = $false

# Write the text of any text-bearing shape in the scratch area to a .txt file.
$EXPORT_SCRATCH_TEXT = $true

# Also render those scratch-area text shapes to PNG, so the formatting/layout is
# preserved as well as the words.
$EXPORT_SCRATCH_TEXT_PNG = $true

# PbPictureResolution
# 3 = 300 DPI
$PNG_RESOLUTION = 3


# ------------------------------------------------------------
# Recursive picture export function
# ------------------------------------------------------------

function Export-PublisherPictures
{
    param
    (
        [Parameter(Mandatory = $true)]
        $Shapes,

        [Parameter(Mandatory = $true)]
        [string]
        $OutputFolder,

        [Parameter(Mandatory = $true)]
        [string]
        $BaseName,

        [Parameter(Mandatory = $true)]
        [int]
        $PageNumber,

        [Parameter(Mandatory = $false)]
        [string]
        $PageLabel = "page",

        [Parameter(Mandatory = $true)]
        [ref]
        $PictureCounter,

        [Parameter(Mandatory = $true)]
        [ref]
        $SuccessCounter,

        [Parameter(Mandatory = $true)]
        [ref]
        $SkipCounter,

        [Parameter(Mandatory = $true)]
        [ref]
        $FailCounter,

        [Parameter(Mandatory = $true)]
        [ref]
        $FileHadFailure,

        # Where each picture sits, for stage 2 to match its PNG to the
        # HTML's copy of it
        $Records = $null
    )

    $shapeCount = $Shapes.Count

    for ($shapeNumber = 1;
         $shapeNumber -le $shapeCount;
         $shapeNumber++) {

        $shape = $null

        try {

            $shape = $Shapes.Item($shapeNumber)
            $shapeType = $shape.Type

            # ----------------------------------------------------
            # Picture or linked picture
            # ----------------------------------------------------

            if (
                $shapeType -eq $PB_PICTURE -or
                $shapeType -eq $PB_LINKED_PICTURE -or
                ($INCLUDE_OLE_OBJECTS -and $shapeType -eq $PB_OLE_OBJECT)
            ) {

                $PictureCounter.Value++

                $pngFileName = "{0}_{1}_{2:D3}_image_{3:D3}.png" -f `
                    $BaseName,
                    $PageLabel,
                    $PageNumber,
                    $PictureCounter.Value

                $pngFilePath = Join-Path `
                    $OutputFolder `
                    $pngFileName

                if ($null -ne $Records) {

                    try {

                        $Records.Add([ordered]@{
                            file     = $pngFileName
                            page     = $(if ($PageLabel -eq "page") { $PageNumber } else { 0 })
                            left     = [double]$shape.Left
                            top      = [double]$shape.Top
                            width    = [double]$shape.Width
                            height   = [double]$shape.Height
                            rotation = [double]$shape.Rotation
                        })
                    }
                    catch { }
                }

                if (Test-Path -LiteralPath $pngFilePath) {

                    Write-Warning "PNG already exists; skipping: $pngFilePath"

                    $SkipCounter.Value++

                    continue
                }

                try {

                    Write-Output `
                        "Exporting image $($PictureCounter.Value) from $PageLabel $PageNumber..."

                    $shape.SaveAsPicture(
                        [string]$pngFilePath,
                        $PNG_RESOLUTION
                    )

                    if (Test-Path -LiteralPath $pngFilePath) {

                        Write-Output "Exported PNG: $pngFilePath"

                        $SuccessCounter.Value++
                    }
                    else {

                        Write-Error "Failed to create PNG: $pngFilePath"

                        $FailCounter.Value++
                        $FileHadFailure.Value = $true
                    }

                }
                catch {

                    Write-Error `
                        "Error exporting image $($PictureCounter.Value) from $PageLabel $PageNumber."

                    Write-Error $_

                    $FailCounter.Value++
                    $FileHadFailure.Value = $true
                }
            }

            # ----------------------------------------------------
            # Grouped shape
            # ----------------------------------------------------

            elseif ($shapeType -eq $PB_GROUP) {

                try {

                    $groupItems = $shape.GroupItems

                    Export-PublisherPictures `
                        -Shapes $groupItems `
                        -OutputFolder $OutputFolder `
                        -BaseName $BaseName `
                        -PageNumber $PageNumber `
                        -PageLabel $PageLabel `
                        -PictureCounter $PictureCounter `
                        -SuccessCounter $SuccessCounter `
                        -SkipCounter $SkipCounter `
                        -FailCounter $FailCounter `
                        -FileHadFailure $FileHadFailure `
                        -Records $Records
                }
                catch {

                    Write-Warning `
                        "Unable to inspect grouped shape on $PageLabel $PageNumber."

                    Write-Warning $_

                    $FileHadFailure.Value = $true
                }
            }

        }
        catch {

            Write-Warning `
                "Unable to inspect shape $shapeNumber on $PageLabel $PageNumber."

            Write-Warning $_

            $FileHadFailure.Value = $true
        }
        finally {

            $shape = $null
        }
    }
}


# ------------------------------------------------------------
# Text layout export
#
# Publisher's HTML export writes tabs as runs of spaces and leaves
# out tab stops, and some of its spacing is wrong. This records each
# paragraph's real text and formatting, in points, for stage 2 to
# match to the HTML by its words.
# ------------------------------------------------------------

function Get-PublisherParagraphs
{
    param
    (
        [Parameter(Mandatory = $true)]
        $TextRange,

        # Lines report no real top, as in an inline text box: follow
        # them by their starts alone
        [switch]
        $NoLineTops,

        # The page's shapes that text wraps around, from
        # Get-PublisherWrapObstacles
        $Obstacles = @(),

        # The frame's columns: a line that starts the next column is
        # higher up than the one before it, not past the paragraph's end
        [int]
        $Columns = 1,

        # A frame that text runs into from a linked one: its bounds
        # (left, top, right, bottom). Its first paragraph's lines start
        # in the frame before; they run on here, higher up the page.
        $LinkedFrame = $null
    )

    $paragraphs = New-Object System.Collections.Generic.List[object]

    # Paragraphs end in a carriage return; the text after the last one is empty.
    $texts = ([string]$TextRange.Text) -split "`r"

    for ($i = 1; $i -le $texts.Count; $i++) {

        if ($texts[$i - 1].Length -eq 0) {
            continue
        }

        try {

            $para = $TextRange.Paragraphs($i, 1)
            $format = $para.ParagraphFormat

            $tabs = New-Object System.Collections.Generic.List[object]
            $tabStops = $format.Tabs

            for ($t = 1; $t -le $tabStops.Count; $t++) {

                $stop = $tabStops.Item($t)

                $tabs.Add([ordered]@{
                    pos   = [double]$stop.Position
                    align = [int]$stop.Alignment
                })
            }

            # Where Publisher puts the paragraph on the page, and the top
            # of each of its lines. Lines() runs on past the paragraph, and
            # past the end of the text it keeps returning the last line, so
            # stop at a line that starts after the paragraph or doesn't move on.
            # lineStarts holds where each line starts in the paragraph's text,
            # so stage 2 can break lines where Publisher does, and lineLefts
            # and lineWidths where each line sits across the page, which
            # moves where text wraps around a picture or another frame.
            # lineJumps holds [start, left] for each word Publisher moves on
            # past a picture in the middle of its line, text on both sides.
            $lineTops = New-Object System.Collections.Generic.List[double]
            $lineJumps = New-Object System.Collections.Generic.List[object]
            $lineStarts = New-Object System.Collections.Generic.List[int]
            $lineLefts = New-Object System.Collections.Generic.List[double]
            $lineWidths = New-Object System.Collections.Generic.List[double]
            $top = $null
            $left = $null
            $height = $null

            try {

                $top = [double]$para.BoundTop
                $left = [double]$para.BoundLeft
                $height = [double]$para.BoundHeight
                # Every property read is a call into Publisher, which runs as
                # its own process, so each one is read once into a variable.
                $paraStart = $para.Start
                $paraEnd = $paraStart + $para.Length
                $prevStart = -1
                $inFrame = {
                    param($x, $y)
                    $x -ge $LinkedFrame[0] - 1 -and $x -le $LinkedFrame[2] -and
                    $y -ge $LinkedFrame[1] - 1 -and $y -le $LinkedFrame[3]
                }

                for ($k = 1; $k -le 500; $k++) {

                    $line = $para.Lines($k, 1)

                    $lineTop = [double]$line.BoundTop
                    $lineLeft = $null
                    # (not a trailing space after the last line, on its row)
                    $nextColumn = $false
                    if ($Columns -gt 1 -and $lineLefts.Count -gt 0) {
                        $lineLeft = [double]$line.BoundLeft
                        $nextColumn = ($lineLeft -gt $lineLefts[$lineLefts.Count - 1] + 18 -and
                                       $lineTop -lt $lineTops[$lineTops.Count - 1] - 1)
                    }
                    # (or the first line in this frame, after the frame before)
                    if (-not $nextColumn -and $null -ne $LinkedFrame -and $lineTops.Count -gt 0) {
                        if ($null -eq $lineLeft) {
                            $lineLeft = [double]$line.BoundLeft
                        }
                        $nextColumn = ((& $inFrame $lineLeft $lineTop) -and -not
                                       (& $inFrame $lineLefts[$lineLefts.Count - 1] $lineTops[$lineTops.Count - 1]))
                    }

                    $lineLength = $line.Length
                    if ($lineLength -eq 0) {
                        break
                    }
                    $lineStart = $line.Start
                    if ($lineStart -ge $paraEnd -or
                        $lineStart -le $prevStart -or
                        (-not $NoLineTops -and $lineTops.Count -gt 0 -and -not $nextColumn -and
                         $lineTop -le $lineTops[$lineTops.Count - 1])) {
                        break
                    }

                    if ($null -eq $lineLeft) {
                        $lineLeft = [double]$line.BoundLeft
                    }
                    $lineWidth = [double]$line.BoundWidth

                    $prevStart = $lineStart
                    $lineTops.Add($lineTop)
                    $lineStarts.Add([int]($lineStart - $paraStart))
                    $lineLefts.Add($lineLeft)
                    $lineWidths.Add($lineWidth)

                    # only a line with a picture inside it can jump, and
                    # reading its words is slow
                    if ($NoLineTops -or $Obstacles.Count -eq 0) {
                        continue
                    }

                    $lineRight = $lineLeft + $lineWidth
                    $lineBottom = $lineTop + [double]$line.BoundHeight
                    $inside = @($Obstacles | Where-Object {
                        $_[1] -lt $lineBottom -and $_[3] -gt $lineTop -and
                        $_[0] -gt $lineLeft + 1 -and $_[0] -lt $lineRight - 1 })

                    if ($inside.Count -eq 0) {
                        continue
                    }

                    $lineEnd = $lineStart + $lineLength
                    $prevRight = $null
                    $prevWord = -1

                    for ($w = 1; $w -le 500; $w++) {

                        $word = $line.Words($w, 1)

                        if ($word.Length -eq 0) {
                            break
                        }
                        $wordStart = $word.Start
                        if ($wordStart -ge $lineEnd -or $wordStart -le $prevWord) {
                            break
                        }

                        $prevWord = $wordStart
                        $wordLeft = [double]$word.BoundLeft

                        if ($null -ne $prevRight -and $wordLeft -gt $prevRight + 4 -and
                            @($inside | Where-Object {
                                $_[0] -lt $wordLeft -and $_[2] -gt $prevRight }).Count -gt 0) {

                            $lineJumps.Add(@([int]($wordStart - $paraStart), $wordLeft))
                        }

                        $prevRight = $wordLeft + [double]$word.BoundWidth
                    }
                }
            }
            catch { }

            $paragraphs.Add([ordered]@{
                top         = $top
                left        = $left
                height      = $height
                lineTops    = $lineTops
                lineStarts  = $lineStarts
                lineLefts   = $lineLefts
                lineWidths  = $lineWidths
                lineJumps   = $lineJumps
                text        = $texts[$i - 1]
                align       = [int]$format.Alignment
                firstIndent = [double]$format.FirstLineIndent
                leftIndent  = [double]$format.LeftIndent
                rightIndent = [double]$format.RightIndent
                spaceBefore = [double]$format.SpaceBefore
                spaceAfter  = [double]$format.SpaceAfter
                lineSpacing = [double]$format.LineSpacing
                lineRule    = [int]$format.LineSpacingRule
                font        = [string]$para.Font.Name
                size        = [double]$para.Font.Size
                tracking    = [double]$para.Font.Tracking
                tabs        = $tabs
            })
        }
        catch {

            Write-Warning "Unable to read paragraph $i of a text frame."
            Write-Warning $_
        }
    }

    return ,$paragraphs
}

function Add-PublisherTextLayout
{
    param
    (
        [Parameter(Mandatory = $true)]
        $Shapes,

        [Parameter(Mandatory = $true)]
        [int]
        $PageNumber,

        [Parameter(Mandatory = $true)]
        $Records,

        # The page's shapes that text wraps around; found from Shapes
        # when not given
        $Obstacles = $null
    )

    if ($null -eq $Obstacles) {
        $Obstacles = Get-PublisherWrapObstacles -Shapes $Shapes
    }

    $shapeCount = $Shapes.Count

    for ($shapeNumber = 1;
         $shapeNumber -le $shapeCount;
         $shapeNumber++) {

        try {

            $shape = $Shapes.Item($shapeNumber)

            if ($shape.Type -eq $PB_GROUP) {

                Add-PublisherTextLayout `
                    -Shapes $shape.GroupItems `
                    -PageNumber $PageNumber `
                    -Records $Records `
                    -Obstacles $Obstacles

                continue
            }

            $record = [ordered]@{
                page   = $PageNumber
                name   = [string]$shape.Name
                left   = [double]$shape.Left
                top    = [double]$shape.Top
                width  = [double]$shape.Width
                height = [double]$shape.Height
            }

            # Shapes without a table or text frame raise here; that is normal.
            $hasTable = $false
            try { $hasTable = ($shape.HasTable -eq -1) } catch { }

            if ($hasTable) {

                $cells = New-Object System.Collections.Generic.List[object]
                $rows = $shape.Table.Rows

                for ($r = 1; $r -le $rows.Count; $r++) {

                    $rowCells = $rows.Item($r).Cells

                    for ($c = 1; $c -le $rowCells.Count; $c++) {

                        # Cells covered by a merge raise; skip them.
                        try {

                            $cell = $rowCells.Item($c)

                            $cells.Add([ordered]@{
                                row        = $r
                                col        = $c
                                valign     = [int]$cell.VerticalTextAlignment
                                margins    = @([double]$cell.MarginLeft, [double]$cell.MarginTop,
                                               [double]$cell.MarginRight, [double]$cell.MarginBottom)
                                paragraphs = (Get-PublisherParagraphs -TextRange $cell.TextRange)
                            })
                        }
                        catch { }
                    }
                }

                $record.cells = $cells
                $Records.Add($record)

                continue
            }

            $textRange = $null
            try {
                if ($shape.HasTextFrame -eq -1) {
                    $textRange = $shape.TextFrame.TextRange
                }
            }
            catch { }

            if ($textRange -and $textRange.Length -gt 0) {

                Add-PublisherTextFrameFields -Record $record -Shape $shape -TextRange $textRange `
                    -Obstacles $Obstacles
                $Records.Add($record)

                Add-PublisherInlineTextLayout `
                    -TextRange $textRange `
                    -PageNumber $PageNumber `
                    -Parent $record.name `
                    -Records $Records
            }
        }
        catch {

            Write-Warning "Unable to read text layout of a shape on page $PageNumber."
            Write-Warning $_
        }
    }
}

# The shapes on a page, in groups too, that text wraps around on every
# side, each as @(left, top, right, bottom) out to its wrapping distance.
function Get-PublisherWrapObstacles
{
    param
    (
        [Parameter(Mandatory = $true)]
        $Shapes
    )

    $obstacles = New-Object System.Collections.Generic.List[object]

    for ($n = 1; $n -le $Shapes.Count; $n++) {

        try {

            $shape = $Shapes.Item($n)

            if ($shape.Type -eq $PB_GROUP) {

                foreach ($o in (Get-PublisherWrapObstacles -Shapes $shape.GroupItems)) {
                    $obstacles.Add($o)
                }

                continue
            }

            $wrap = $shape.TextWrap

            if ($wrap.Type -ne $PB_WRAP_SQUARE -and $wrap.Type -ne $PB_WRAP_TIGHT) {
                continue
            }

            $obstacles.Add(@(
                ([double]$shape.Left - [double]$wrap.DistanceLeft),
                ([double]$shape.Top - [double]$wrap.DistanceTop),
                ([double]$shape.Left + [double]$shape.Width + [double]$wrap.DistanceRight),
                ([double]$shape.Top + [double]$shape.Height + [double]$wrap.DistanceBottom)))
        }
        catch { }
    }

    return ,$obstacles
}

function Add-PublisherTextFrameFields
{
    param
    (
        [Parameter(Mandatory = $true)]
        $Record,

        [Parameter(Mandatory = $true)]
        $Shape,

        [Parameter(Mandatory = $true)]
        $TextRange,

        [switch]
        $NoLineTops,

        $Obstacles = @()
    )

    $frame = $Shape.TextFrame

    # pbTextFrame (17) or a shape with text, such as an autoshape
    $Record.type = [int]$Shape.Type
    $Record.valign = [int]$frame.VerticalTextAlignment
    $Record.margins = @([double]$frame.MarginLeft, [double]$frame.MarginTop,
                        [double]$frame.MarginRight, [double]$frame.MarginBottom)
    $columns = 1
    try { $columns = [Math]::Max([int]$frame.Columns, 1) } catch { }
    if ($columns -gt 1) {
        $Record.columns = $columns
    }
    $linked = $null
    try {
        if ($frame.HasPreviousLink -eq -1) {
            $linked = @([double]$Shape.Left, [double]$Shape.Top,
                        ([double]$Shape.Left + [double]$Shape.Width),
                        ([double]$Shape.Top + [double]$Shape.Height))
        }
    }
    catch { }
    $Record.paragraphs = (Get-PublisherParagraphs -TextRange $TextRange -NoLineTops:$NoLineTops `
                              -Obstacles $Obstacles -Columns $columns -LinkedFrame $linked)

    # Text that doesn't fit is hidden; the export still writes it.
    $overflowing = $false
    try { $overflowing = [bool]$frame.Overflowing } catch { }
    $Record.overflowing = $overflowing
}

# A text box placed in another text box's text, which the HTML export
# writes only as a picture. Records it like any text frame, with
# inline = true and the name of the frame holding it, so stage 2 can
# rebuild it as text where Publisher puts it.
function Add-PublisherInlineTextLayout
{
    param
    (
        [Parameter(Mandatory = $true)]
        $TextRange,

        [Parameter(Mandatory = $true)]
        [int]
        $PageNumber,

        [Parameter(Mandatory = $true)]
        [string]
        $Parent,

        [Parameter(Mandatory = $true)]
        $Records,

        # What moves the holding frame's own positions onto the page,
        # when it is an inline text box itself
        [double]
        $ShiftX = 0,

        [double]
        $ShiftY = 0,

        # Where each of TextRange's inline shapes really sits, [left, top],
        # read from a measured copy of the holding box
        $Positions = $null
    )

    $inlineShapes = $null
    try { $inlineShapes = $TextRange.InlineShapes } catch { }

    if (-not $inlineShapes -or $inlineShapes.Count -eq 0) {
        return
    }

    for ($k = 1; $k -le $inlineShapes.Count; $k++) {

        try {

            $shape = $inlineShapes.Item($k)

            $innerRange = $null
            try {
                if ($shape.HasTextFrame -eq -1) {
                    $innerRange = $shape.TextFrame.TextRange
                }
            }
            catch { }

            if (-not $innerRange -or $innerRange.Length -eq 0) {
                continue
            }

            # Where the box sits is where its place in the text is: the
            # shape's own Left and Top come out a margin's width further in.
            # In an inline text box, that place is off by as much as the
            # holding box's own is; its measured copy says where it is.
            $left = $null
            $top = $null

            if ($Positions -and $Positions.Count -ge $k -and $Positions[$k - 1]) {

                $left = $Positions[$k - 1][0]
                $top = $Positions[$k - 1][1]
            }

            if ($null -eq $left -or [math]::Abs($left) -gt 5000 -or [math]::Abs($top) -gt 5000) {

                try {

                    $anchor = $shape.InlineTextRange
                    $left = [double]$anchor.BoundLeft
                    $top = [double]$anchor.BoundTop
                }
                catch { }
            }

            if ($null -eq $left -or [math]::Abs($left) -gt 5000 -or [math]::Abs($top) -gt 5000) {

                $left = [double]$shape.Left
                $top = [double]$shape.Top

                if ([math]::Abs($left) -gt 5000 -or [math]::Abs($top) -gt 5000) {

                    $left += $ShiftX
                    $top += $ShiftY
                }
            }

            # Off the active page, an inline shape reports a position
            # thousands of points off the page.
            if ([math]::Abs($left) -gt 5000 -or [math]::Abs($top) -gt 5000) {
                continue
            }

            $record = [ordered]@{
                page   = $PageNumber
                name   = [string]$shape.Name
                left   = $left
                top    = $top
                width  = [double]$shape.Width
                height = [double]$shape.Height
                inline = $true
                parent = $Parent
            }

            Add-PublisherTextFrameFields -Record $record -Shape $shape -TextRange $innerRange -NoLineTops

            # Publisher reports every paragraph and line of an inline text
            # box's own text at one point far off the page, though their
            # line starts are right. Without a measured copy (below), keep
            # only the starts, so stage 2 breaks lines where Publisher does
            # and flows the text from the box's top. A text box inside this
            # one reports its position from that same point, standing for
            # this box's top left corner.
            $dx = 0.0
            $dy = 0.0
            $first = @($record.paragraphs | Where-Object { $null -ne $_.top -and $null -ne $_.left })

            if ($first.Count -gt 0 -and [math]::Abs($first[0].top) -gt 5000) {

                $dx = $left - $first[0].left
                $dy = $top - $first[0].top
            }

            # A copy of the box moved out of the text flow, where the box
            # sits, does report its lines. Their positions stand for the
            # box's own when they break in the same places. The copy is
            # only for measuring: it goes again before the HTML export.
            # The copy's own inline shapes report their places too, which
            # stand for where this box's ones are.
            $measured = $null
            $copy = $null
            $positions = New-Object System.Collections.Generic.List[object]

            try {

                $copy = $shape.Duplicate()
                $copy.MoveOutOfTextFlow()
                $copy.Left = $left
                $copy.Top = $top
                $copyRange = $copy.TextFrame.TextRange
                $measured = Get-PublisherParagraphs -TextRange $copyRange

                for ($j = 1; $j -le $copyRange.InlineShapes.Count; $j++) {

                    $at = $null
                    try {
                        $anchor = $copyRange.InlineShapes.Item($j).InlineTextRange
                        $at = @([double]$anchor.BoundLeft, [double]$anchor.BoundTop)
                    }
                    catch { }
                    $positions.Add($at)
                }
            }
            catch {

                $measured = $null
            }
            finally {

                if ($copy) {
                    try { $copy.Delete() } catch { }
                }
            }

            $same = $null -ne $measured -and $measured.Count -eq $record.paragraphs.Count

            for ($i = 0; $same -and $i -lt $measured.Count; $i++) {

                $a = @($measured[$i].lineStarts)
                $b = @($record.paragraphs[$i].lineStarts)
                $same = $null -ne $measured[$i].top -and $a.Count -gt 0 -and
                    $a.Count -eq $b.Count -and ($a -join ',') -eq ($b -join ',')
            }

            for ($i = 0; $i -lt $record.paragraphs.Count; $i++) {

                $p = $record.paragraphs[$i]

                if ($same) {

                    $m = $measured[$i]
                    $p.top = $m.top
                    $p.left = $m.left
                    $p.height = $m.height
                    $p.lineTops = $m.lineTops
                    $p.lineLefts = $m.lineLefts
                    $p.lineWidths = $m.lineWidths
                    continue
                }

                $p.top = $null
                $p.left = $null
                $p.height = $null
                $p.lineTops.Clear()
                $p.lineLefts.Clear()
                $p.lineWidths.Clear()
            }

            $Records.Add($record)

            Add-PublisherInlineTextLayout `
                -TextRange $innerRange `
                -PageNumber $PageNumber `
                -Parent $record.name `
                -Records $Records `
                -ShiftX $dx `
                -ShiftY $dy `
                -Positions $positions
        }
        catch {

            Write-Warning "Unable to read text layout of an inline text box on page $PageNumber."
            Write-Warning $_
        }
    }
}


# ------------------------------------------------------------
# Recursive TEXT export function
#
# Used for the scratch area, whose contents never appear in the
# HTML export. Rather than testing for a specific shape type, this
# asks every shape whether it has a TextFrame with text in it, so
# text boxes, autoshapes with captions and WordArt are all caught.
# ------------------------------------------------------------

function Export-PublisherTextShapes
{
    param
    (
        [Parameter(Mandatory = $true)]
        $Shapes,

        [Parameter(Mandatory = $true)]
        [string]
        $OutputFolder,

        [Parameter(Mandatory = $true)]
        [string]
        $BaseName,

        [Parameter(Mandatory = $true)]
        [int]
        $PageNumber,

        [Parameter(Mandatory = $false)]
        [string]
        $PageLabel = "scratch",

        [Parameter(Mandatory = $false)]
        [AllowEmptyString()]
        [string]
        $TextFilePath = "",

        [Parameter(Mandatory = $true)]
        [ref]
        $TextCounter,

        [Parameter(Mandatory = $true)]
        [ref]
        $PictureCounter,

        [Parameter(Mandatory = $true)]
        [ref]
        $SuccessCounter,

        [Parameter(Mandatory = $true)]
        [ref]
        $SkipCounter,

        [Parameter(Mandatory = $true)]
        [ref]
        $FailCounter,

        [Parameter(Mandatory = $true)]
        [ref]
        $FileHadFailure
    )

    $shapeCount = $Shapes.Count

    for ($shapeNumber = 1;
         $shapeNumber -le $shapeCount;
         $shapeNumber++) {

        $shape = $null

        try {

            $shape = $Shapes.Item($shapeNumber)
            $shapeType = $shape.Type

            # ----------------------------------------------------
            # Recurse into groups
            # ----------------------------------------------------

            if ($shapeType -eq $PB_GROUP) {

                try {

                    Export-PublisherTextShapes `
                        -Shapes $shape.GroupItems `
                        -OutputFolder $OutputFolder `
                        -BaseName $BaseName `
                        -PageNumber $PageNumber `
                        -PageLabel $PageLabel `
                        -TextFilePath $TextFilePath `
                        -TextCounter $TextCounter `
                        -PictureCounter $PictureCounter `
                        -SuccessCounter $SuccessCounter `
                        -SkipCounter $SkipCounter `
                        -FailCounter $FailCounter `
                        -FileHadFailure $FileHadFailure
                }
                catch {

                    Write-Warning `
                        "Unable to inspect grouped shape for text on $PageLabel $PageNumber."

                    Write-Warning $_

                    $FileHadFailure.Value = $true
                }

                continue
            }

            # ----------------------------------------------------
            # Does this shape carry text?
            # Shapes without a text frame raise here; that is normal.
            # ----------------------------------------------------

            $shapeText = $null

            try {
                $shapeText = $shape.TextFrame.TextRange.Text
            }
            catch {
                $shapeText = $null
            }

            if ([string]::IsNullOrWhiteSpace($shapeText)) {
                continue
            }

            $TextCounter.Value++

            # Publisher separates paragraphs with CR; normalise for
            # Windows text editors.

            $normalisedText = $shapeText -replace "`r`n", "`n"
            $normalisedText = $normalisedText -replace "`r", "`n"
            $normalisedText = $normalisedText -replace "`n", [Environment]::NewLine

            $shapeName = ""

            try {
                $shapeName = $shape.Name
            }
            catch {
                $shapeName = ""
            }

            $label = "text block $($TextCounter.Value)"

            if ($shapeName) {
                $label = "$label - $shapeName"
            }

            Write-Output "Found $label on $PageLabel $PageNumber."

            # ----------------------------------------------------
            # Append to the text file
            # ----------------------------------------------------

            if ($TextFilePath) {

                try {

                    $block = @()
                    $block += "==================================================="
                    $block += "$PageLabel $PageNumber - $label (shape type $shapeType)"
                    $block += "==================================================="
                    $block += $normalisedText
                    $block += ""

                    Add-Content `
                        -LiteralPath $TextFilePath `
                        -Value ($block -join [Environment]::NewLine) `
                        -Encoding UTF8 `
                        -ErrorAction Stop
                }
                catch {

                    Write-Error "Unable to write text to: $TextFilePath"
                    Write-Error $_

                    $FileHadFailure.Value = $true
                }
            }

            # ----------------------------------------------------
            # Optionally render the text shape to PNG as well
            # ----------------------------------------------------

            if ($EXPORT_SCRATCH_TEXT_PNG) {

                $PictureCounter.Value++

                $pngFileName = "{0}_{1}_{2:D3}_text_{3:D3}.png" -f `
                    $BaseName,
                    $PageLabel,
                    $PageNumber,
                    $PictureCounter.Value

                $pngFilePath = Join-Path `
                    $OutputFolder `
                    $pngFileName

                if (Test-Path -LiteralPath $pngFilePath) {

                    Write-Warning "PNG already exists; skipping: $pngFilePath"

                    $SkipCounter.Value++
                }
                else {

                    try {

                        $shape.SaveAsPicture(
                            [string]$pngFilePath,
                            $PNG_RESOLUTION
                        )

                        if (Test-Path -LiteralPath $pngFilePath) {

                            Write-Output "Exported PNG: $pngFilePath"

                            $SuccessCounter.Value++
                        }
                        else {

                            Write-Error "Failed to create PNG: $pngFilePath"

                            $FailCounter.Value++
                            $FileHadFailure.Value = $true
                        }

                    }
                    catch {

                        Write-Error `
                            "Error rendering $label on $PageLabel $PageNumber."

                        Write-Error $_

                        $FailCounter.Value++
                        $FileHadFailure.Value = $true
                    }
                }
            }

        }
        catch {

            Write-Warning `
                "Unable to inspect shape $shapeNumber for text on $PageLabel $PageNumber."

            Write-Warning $_

            $FileHadFailure.Value = $true
        }
        finally {

            $shape = $null
        }
    }
}


try {

    $files = Get-ChildItem $Filter -File -Recurse:$Recurse

    if (-not $files) {
        Write-Error "No Publisher files found for the filter: $Filter"
        exit 1
    }

    Write-Output ""
    Write-Output "Starting Publisher conversion..."
    Write-Output ""

    try {
        $app = New-Object -ComObject Publisher.Application
    }
    catch {
        Write-Error "Microsoft Publisher is not installed or accessible."
        exit 1
    }

    # ------------------------------------------------------------
    # Counters
    # ------------------------------------------------------------

    $fileSuccessCount = 0
    $fileFailCount = 0

    $htmlSuccessCount = 0
    $htmlFailCount = 0

    $pngSuccessCount = 0
    $pngSkipCount = 0
    $pngFailCount = 0

    $scratchTextCount = 0

#   $pictureCount = 0

    foreach ($file in $files) {

        if ($file.Extension -ine ".pub") {
            continue
        }

        $doc = $null
        $page = $null

        $fileFullName = $file.FullName
        # Trimmed: Windows can't hold a folder or file name ending in a
        # space, so "My Flyer .pub" would otherwise fail to export.
        $baseName = $file.BaseName.Trim()
        $sourceDirectory = $file.DirectoryName

        # --------------------------------------------------------
        # Create output folder
        # --------------------------------------------------------

        $outputFolder = Join-Path `
            $sourceDirectory `
            $baseName

        Write-Output ""
        Write-Output "=============================================="
        Write-Output "Source: $fileFullName"
        Write-Output "Output: $outputFolder"
        Write-Output "=============================================="

        try {

            if (-not (Test-Path -LiteralPath $outputFolder)) {

                New-Item `
                    -ItemType Directory `
                    -Path $outputFolder `
                    -Force `
                    -ErrorAction Stop |
                    Out-Null

                Write-Output "Created output folder."
            }
            else {

                Write-Output "Output folder already exists."
            }

        }
        catch {

            Write-Error "Unable to create output folder: $outputFolder"
            Write-Error $_

            $fileFailCount++

            continue
        }

        # --------------------------------------------------------
        # Publisher 2010 crashes (MSVCR90 invalid parameter) when
        # it saves to a path of 260 characters or more, which loses
        # the rest of the publication. Skip it with a clear error.
        # --------------------------------------------------------

        $longestPath = Join-Path `
            $outputFolder `
            ($baseName + "_scratch_000_image_000.png")

        if ($longestPath.Length -gt 259) {

            Write-Error ("Output paths would be too long for Publisher " +
                "($($longestPath.Length) characters; the limit is 259). " +
                "Move or rename the publication so the folder path is " +
                "$($longestPath.Length - 259) characters shorter: $fileFullName")

            $fileFailCount++

            continue
        }

        # --------------------------------------------------------
        # Open Publisher document
        # --------------------------------------------------------

        try {

            $doc = $app.Open($fileFullName)

        }
        catch {

            Write-Error "Error opening file: $fileFullName"
            Write-Error $_

            $fileFailCount++

            continue
        }

        if (-not $doc) {

            Write-Error "Failed to open file: $fileFullName"

            $fileFailCount++

            continue
        }

        $thisFileHadFailure = $false

        try {

            # ====================================================
            # TEXT LAYOUT
            # ====================================================
            # Each paragraph's real text, with its tabs, and its
            # formatting, for stage 2. Master pages are page 0.
            # Before exporting pictures: once SaveAsPicture has
            # rendered a page, Publisher moves table text below a cell
            # that runs past its bottom, and gives the text it hides
            # there bounds too, though it draws neither.

            $textLayoutPath = Join-Path `
                $outputFolder `
                ($baseName + "_text.json")

            if ((Test-Path -LiteralPath $textLayoutPath) -and -not $RefreshTextLayout) {

                Write-Output "Text layout file already exists; not rewriting: $textLayoutPath"
            }
            else {

                try {

                    # Bounds snap to screen pixels at the current zoom: about
                    # 1.8pt at the default 37%, 0.2pt at 400%.
                    try { $doc.ActiveView.Zoom = 400 } catch { }

                    $layoutRecords = New-Object System.Collections.Generic.List[object]

                    for ($pageNumber = 1; $pageNumber -le $doc.Pages.Count; $pageNumber++) {

                        # Inline text boxes report their position only on
                        # the active page.
                        try {
                            $doc.ActiveView.ActivePage = $doc.Pages.Item($pageNumber)
                            $doc.ActiveView.Zoom = 400
                        }
                        catch { }

                        Add-PublisherTextLayout `
                            -Shapes $doc.Pages.Item($pageNumber).Shapes `
                            -PageNumber $pageNumber `
                            -Records $layoutRecords
                    }

                    for ($masterNumber = 1; $masterNumber -le $doc.MasterPages.Count; $masterNumber++) {

                        Add-PublisherTextLayout `
                            -Shapes $doc.MasterPages.Item($masterNumber).Shapes `
                            -PageNumber 0 `
                            -Records $layoutRecords
                    }

                    # version 2 records inline text boxes
                    $layout = [ordered]@{
                        version = 2
                        units   = "pt"
                        shapes  = $layoutRecords
                    }

                    $json = ConvertTo-Json -InputObject $layout -Depth 10

                    [System.IO.File]::WriteAllText(
                        [string]$textLayoutPath,
                        $json,
                        (New-Object System.Text.UTF8Encoding $false))

                    Write-Output "Text layout: $($layoutRecords.Count) text frame(s) and table(s)"
                }
                catch {

                    Write-Warning "Unable to record the text layout."
                    Write-Warning $_
                }
            }


            # ====================================================
            # INDIVIDUAL PICTURE EXPORT
            # ====================================================

            Write-Output ""
            Write-Output "Searching publication for pictures..."

           $pictureCount = 0
            $pictureRecords = New-Object System.Collections.Generic.List[object]

            try {

                $pageCount = $doc.Pages.Count

                for (
                    $pageNumber = 1;
                    $pageNumber -le $pageCount;
                    $pageNumber++
                ) {

                    try {

                        $page = $doc.Pages.Item($pageNumber)

                        Export-PublisherPictures `
                            -Shapes $page.Shapes `
                            -OutputFolder $outputFolder `
                            -BaseName $baseName `
                            -PageNumber $pageNumber `
                            -PictureCounter ([ref]$pictureCount) `
                            -SuccessCounter ([ref]$pngSuccessCount) `
                            -SkipCounter ([ref]$pngSkipCount) `
                            -FailCounter ([ref]$pngFailCount) `
                            -FileHadFailure ([ref]$thisFileHadFailure) `
                            -Records $pictureRecords

                    }
                    catch {

                        Write-Error `
                            "Error examining page $pageNumber."

                        Write-Error $_

                        $thisFileHadFailure = $true
                    }
                    finally {

                        $page = $null
                    }
                }

                # ------------------------------------------------
                # Master pages (backgrounds, logos, etc. placed on
                # a master page are not part of Page.Shapes above)
                # ------------------------------------------------

                $masterPageCount = $doc.MasterPages.Count

                for (
                    $masterPageNumber = 1;
                    $masterPageNumber -le $masterPageCount;
                    $masterPageNumber++
                ) {

                    try {

                        $masterPage = $doc.MasterPages.Item($masterPageNumber)

                        Export-PublisherPictures `
                            -Shapes $masterPage.Shapes `
                            -OutputFolder $outputFolder `
                            -BaseName $baseName `
                            -PageNumber $masterPageNumber `
                            -PageLabel "masterpage" `
                            -PictureCounter ([ref]$pictureCount) `
                            -SuccessCounter ([ref]$pngSuccessCount) `
                            -SkipCounter ([ref]$pngSkipCount) `
                            -FailCounter ([ref]$pngFailCount) `
                            -FileHadFailure ([ref]$thisFileHadFailure) `
                            -Records $pictureRecords

                    }
                    catch {

                        Write-Error `
                            "Error examining master page $masterPageNumber."

                        Write-Error $_

                        $thisFileHadFailure = $true
                    }
                    finally {

                        $masterPage = $null
                    }
                }

                # ------------------------------------------------
                # Scratch area (the pasteboard beside the pages).
                # Draft / unused objects parked off the canvas live
                # here and are NOT part of Page.Shapes or
                # MasterPage.Shapes, nor of the HTML export, so they
                # must be scanned separately. There is one scratch
                # area per publication.
                # ------------------------------------------------

                try {

                    $scratchArea = $doc.ScratchArea

                    if ($scratchArea) {

                        $scratchShapes = $scratchArea.Shapes

                        if ($scratchShapes -and $scratchShapes.Count -gt 0) {

                            Write-Output ""
                            Write-Output "Scanning scratch area (off-canvas / draft objects)..."

                            Export-PublisherPictures `
                                -Shapes $scratchShapes `
                                -OutputFolder $outputFolder `
                                -BaseName $baseName `
                                -PageNumber 0 `
                                -PageLabel "scratch" `
                                -PictureCounter ([ref]$pictureCount) `
                                -SuccessCounter ([ref]$pngSuccessCount) `
                                -SkipCounter ([ref]$pngSkipCount) `
                                -FailCounter ([ref]$pngFailCount) `
                                -FileHadFailure ([ref]$thisFileHadFailure)

                            # --- text boxes on the pasteboard -------------

                            if ($EXPORT_SCRATCH_TEXT) {

                                $scratchTextPath = Join-Path `
                                    $outputFolder `
                                    ($baseName + "_scratch_text.txt")

                                if (Test-Path -LiteralPath $scratchTextPath) {

                                    Write-Warning `
                                        "Scratch text file already exists; not rewriting: $scratchTextPath"

                                    $scratchTextPath = ""
                                }

                                $thisFileTextCount = 0

                                Export-PublisherTextShapes `
                                    -Shapes $scratchShapes `
                                    -OutputFolder $outputFolder `
                                    -BaseName $baseName `
                                    -PageNumber 0 `
                                    -PageLabel "scratch" `
                                    -TextFilePath $scratchTextPath `
                                    -TextCounter ([ref]$thisFileTextCount) `
                                    -PictureCounter ([ref]$pictureCount) `
                                    -SuccessCounter ([ref]$pngSuccessCount) `
                                    -SkipCounter ([ref]$pngSkipCount) `
                                    -FailCounter ([ref]$pngFailCount) `
                                    -FileHadFailure ([ref]$thisFileHadFailure)

                                $scratchTextCount += $thisFileTextCount

                                if ($thisFileTextCount -eq 0) {

                                    Write-Output "No text found in the scratch area."
                                }
                                elseif ($scratchTextPath) {

                                    Write-Output `
                                        "Exported scratch text ($thisFileTextCount block(s)): $scratchTextPath"
                                }
                            }
                        }
                        else {

                            Write-Output "Scratch area contains no shapes."
                        }
                    }

                }
                catch {

                    Write-Warning "Unable to inspect the scratch area for this publication."
                    Write-Warning $_

                    $thisFileHadFailure = $true
                }
                finally {

                    $scratchShapes = $null
                    $scratchArea = $null
                }

                if ($pictureCount -eq 0) {

                    if ($thisFileHadFailure) {

                        Write-Output `
                            "No pictures were identified, but errors occurred while scanning the publication; results may be incomplete."
                    }
                    else {

                        Write-Output `
                            "No picture objects found in publication."
                    }
                }
                else {

                    Write-Output `
                        "Pictures found: $pictureCount"
                }

            }
            catch {

                Write-Error `
                    "Error while scanning publication for pictures."

                Write-Error $_

                $thisFileHadFailure = $true
            }


            # ====================================================
            # PICTURE POSITIONS
            # ====================================================
            # Where each exported picture sits on its page, in points
            # (page 0 for a master page), so stage 2 can swap each PNG in
            # for the HTML picture in the same place. The HTML also holds
            # pictures of WordArt and shapes, so matching in order fails.

            $picturesPath = Join-Path `
                $outputFolder `
                ($baseName + "_pictures.json")

            if (Test-Path -LiteralPath $picturesPath) {

                Write-Output "Picture positions file already exists; not rewriting: $picturesPath"
            }
            elseif ($pictureRecords.Count -gt 0) {

                try {

                    $json = ConvertTo-Json -InputObject ([ordered]@{
                        version  = 1
                        units    = "pt"
                        pictures = $pictureRecords
                    }) -Depth 5

                    [System.IO.File]::WriteAllText(
                        [string]$picturesPath,
                        $json,
                        (New-Object System.Text.UTF8Encoding $false))

                    Write-Output "Picture positions: $($pictureRecords.Count) picture(s)"
                }
                catch {

                    Write-Warning "Unable to record the picture positions."
                    Write-Warning $_
                }
            }


            # ====================================================
            # PAGE SIZE
            # ====================================================
            # Publisher's HTML sizes its page wrapper to the content, not
            # the page, and sometimes writes a malformed height. Record the
            # real page size, in inches, for stage 2.

            $pageSizePath = Join-Path `
                $outputFolder `
                ($baseName + "_pagesize.txt")

            if (Test-Path -LiteralPath $pageSizePath) {

                Write-Output "Page size file already exists; not rewriting: $pageSizePath"
            }
            else {

                try {

                    $inv = [System.Globalization.CultureInfo]::InvariantCulture
                    $pageWidthIn = ([double]$doc.PageSetup.PageWidth / 72).ToString("0.####", $inv)
                    $pageHeightIn = ([double]$doc.PageSetup.PageHeight / 72).ToString("0.####", $inv)

                    Set-Content `
                        -LiteralPath $pageSizePath `
                        -Value "$pageWidthIn $pageHeightIn" `
                        -Encoding ASCII `
                        -ErrorAction Stop

                    Write-Output "Page size: $pageWidthIn x $pageHeightIn in"
                }
                catch {

                    Write-Warning "Unable to record the page size."
                    Write-Warning $_
                }
            }


            # ====================================================
            # PAGE SPREADS
            # ====================================================
            # A shape that crosses the fold of a two-page spread belongs to
            # one page only, and the HTML exports it with that page. Record
            # each page's spread and its offset within it, in points, so
            # stage 2 can put the part across the fold on the other page:
            # one line per page, "<spread> <x offset> <y offset>".

            $spreadsPath = Join-Path `
                $outputFolder `
                ($baseName + "_spreads.txt")

            if (Test-Path -LiteralPath $spreadsPath) {

                Write-Output "Spreads file already exists; not rewriting: $spreadsPath"
            }
            else {

                try {

                    $inv = [System.Globalization.CultureInfo]::InvariantCulture
                    $spreadLines = @()
                    $spreadNo = 0
                    $spreadLeft = 0

                    foreach ($page in $doc.Pages) {

                        if ($spreadLeft -le 0) {

                            $spreadNo++
                            $spreadLeft = [int]$page.ReaderSpread.PageCount
                        }
                        $spreadLeft--

                        $spreadLines += "{0} {1} {2}" -f $spreadNo,
                            ([double]$page.XOffsetWithinReaderSpread).ToString("0.####", $inv),
                            ([double]$page.YOffsetWithinReaderSpread).ToString("0.####", $inv)
                    }

                    Set-Content `
                        -LiteralPath $spreadsPath `
                        -Value $spreadLines `
                        -Encoding ASCII `
                        -ErrorAction Stop

                    Write-Output "Spreads: $($doc.Pages.Count) page(s) on $spreadNo spread(s)"
                }
                catch {

                    Write-Warning "Unable to record the page spreads."
                    Write-Warning $_
                }
            }


            # ====================================================
            # HTML EXPORT
            # ====================================================

            Write-Output ""
            Write-Output "Exporting filtered HTML..."

            $htmlBasePath = Join-Path `
                $outputFolder `
                $baseName

            $htmlFilePath = $htmlBasePath + ".htm"

            if (Test-Path -LiteralPath $htmlFilePath) {

                Write-Warning `
                    "HTML already exists; skipping: $htmlFilePath"

            }
            else {

                try {

                    # [string]: Publisher 2010's SaveAs hangs when handed
                    # Join-Path's wrapped PowerShell object instead of a string.
                    $doc.SaveAs(
                        [string]$htmlBasePath,
                        $HTML_FILTERED_FORMAT,
                        $false
                    )

                    if (Test-Path -LiteralPath $htmlFilePath) {

                        Write-Output `
                            "Exported HTML: $htmlFilePath"

                        $htmlSuccessCount++
                    }
                    else {

                        Write-Error `
                            "Expected HTML file was not created: $htmlFilePath"

                        $htmlFailCount++
                        $thisFileHadFailure = $true
                    }

                }
                catch {

                    Write-Error `
                        "Error exporting HTML: $fileFullName"

                    Write-Error $_

                    $htmlFailCount++
                    $thisFileHadFailure = $true
                }
            }


            # ====================================================
            # Per-file result
            # ====================================================

            if ($thisFileHadFailure) {

                $fileFailCount++

                Write-Warning `
                    "Completed with one or more errors: $fileFullName"
            }
            else {

                $fileSuccessCount++

                Write-Output `
                    "Successfully processed: $fileFullName"
            }

        }
        finally {

            try {

                if ($doc) {

                    $doc.Close()

                    $doc = $null
                }

            }
            catch {
            }
        }
    }


    # ============================================================
    # FINAL SUMMARY
    # ============================================================

    Write-Output ""
    Write-Output "=============================================="
    Write-Output "Publisher Conversion Complete"
    Write-Output "=============================================="
    Write-Output ""
    Write-Output "Publisher files:"
    Write-Output "  Successful: $fileSuccessCount"
    Write-Output "  Failed:     $fileFailCount"
    Write-Output ""
    Write-Output "HTML exports:"
    Write-Output "  Successful: $htmlSuccessCount"
    Write-Output "  Failed:     $htmlFailCount"
    Write-Output ""
    Write-Output "PNG image exports:"
    Write-Output "  Successful: $pngSuccessCount"
    Write-Output "  Skipped (already existed): $pngSkipCount"
    Write-Output "  Failed:     $pngFailCount"
    Write-Output ""
    Write-Output "Scratch-area text blocks found: $scratchTextCount"
    Write-Output ""
    Write-Output "=============================================="

}
catch {

    Write-Error $_

}
finally {

    try {

        if ($app) {

            $app.Quit()

            $app = $null
        }

    }
    catch {
    }

    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
}