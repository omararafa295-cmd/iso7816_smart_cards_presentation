param(
    [string]$InputPptx  = (Join-Path $PSScriptRoot "..\dist\ISO_IEC_7816_Unanimated.pptx"),
    [string]$PlanJson   = (Join-Path $PSScriptRoot "..\dist\anim_plan_32.json"),
    [string]$OutputPptx = (Join-Path $PSScriptRoot "..\dist\ISO_IEC_7816_Smart_Cards_Final_Animated.pptx"),
    [string]$QaDir      = ""
)

$ErrorActionPreference = "Stop"
$inPath  = (Resolve-Path $InputPptx).Path
$planRaw = Get-Content (Resolve-Path $PlanJson).Path -Raw -Encoding UTF8 | ConvertFrom-Json

$app = New-Object -ComObject PowerPoint.Application
$app.Visible = [Microsoft.Office.Core.MsoTriState]::msoTrue

try {
    $pres = $app.Presentations.Open($inPath, $false, $false, $true)
    Write-Output "Opened presentation ($($pres.Slides.Count) slides)"

    $ppEffectFadeSmoothly   = 3849
    $msoAnimEffectFade      = 10
    $msoAnimEffectWipe      = 22
    $msoAnimTriggerWithPrev = 2
    $msoAnimDirectionLeft   = 1

    foreach ($sPlan in $planRaw) {
        $sIdx = [int]$sPlan.slide
        $slide = $pres.Slides.Item($sIdx)
        $tr = $slide.SlideShowTransition
        $tr.EntryEffect    = $ppEffectFadeSmoothly
        $tr.Duration       = 0.45
        $tr.AdvanceOnClick = -1
        $tr.AdvanceOnTime  = 0

        $idMap = @{}
        for ($k = 1; $k -le $slide.Shapes.Count; $k++) {
            $sh = $slide.Shapes.Item($k)
            $idMap[[int]$sh.Id] = $sh
        }

        $seq = $slide.TimeLine.MainSequence
        while ($seq.Count -gt 0) { $seq.Item(1).Delete() }

        $delay = [single]0.05
        $added = 0
        foreach ($grp in $sPlan.groups) {
            $effCode = if ($grp.effect -eq "wipe") { $msoAnimEffectWipe } else { $msoAnimEffectFade }
            foreach ($sid in $grp.ids) {
                $tSh = $idMap[[int]$sid]
                if ($null -ne $tSh) {
                    $eff = $seq.AddEffect($tSh, $effCode, 0, $msoAnimTriggerWithPrev)
                    if ($effCode -eq $msoAnimEffectWipe) {
                        try { $eff.EffectParameters.Direction = $msoAnimDirectionLeft } catch {}
                    }
                    $eff.Timing.TriggerDelayTime = [single]$delay
                    $eff.Timing.Duration         = [single]0.38
                    $added++
                }
            }
            $delay += [single]0.14
        }
        Write-Output ("Slide {0:D2}: groups={1}, animated_shapes={2}" -f $sIdx, $sPlan.groups.Count, $added)
    }

    $outFull = [System.IO.Path]::GetFullPath($OutputPptx)
    $pres.SaveCopyAs($outFull)
    Write-Output "Saved animated presentation -> $outFull"

    if ($QaDir -ne "") {
        New-Item -ItemType Directory -Force -Path $QaDir | Out-Null
        for ($i = 1; $i -le $pres.Slides.Count; $i++) {
            $png = Join-Path $QaDir ("slide_{0:D2}.png" -f $i)
            $pres.Slides.Item($i).Export($png, "PNG", 3000, 1688)
        }
        Write-Output "Exported $($pres.Slides.Count) PNGs -> $QaDir"
    }
    $pres.Close()
} finally {
    $app.Quit()
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($app) | Out-Null
}
