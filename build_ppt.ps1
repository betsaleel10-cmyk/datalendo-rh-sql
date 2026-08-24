# Génère la présentation PowerPoint "Analyse RH - DataLendo" pour la Direction.
$ErrorActionPreference = "Stop"
$scratch = "C:\Users\Rebecca\AppData\Local\Temp\claude\c--Users-Rebecca-Desktop-Projet-RH-DataLendo\55cec2ec-5815-4518-be29-32e01ac14a65\scratchpad"
$outPath = Join-Path $scratch "Analyse_RH_DataLendo.pptx"
$logPath = Join-Path $scratch "build_ppt_log.txt"
Remove-Item $logPath -ErrorAction SilentlyContinue
function Log($msg) { Add-Content -Path $logPath -Value ("$(Get-Date -Format 'HH:mm:ss.fff') $msg") }
Log "start"

function RGB($r,$g,$b) { return $r + $g*256 + $b*65536 }
$cNavy   = RGB 26 43 74      # fond titre / accents forts
$cNavy2  = RGB 31 56 100
$cTeal   = RGB 46 158 150
$cRed    = RGB 192 57 43
$cAmber  = RGB 217 119 6
$cGray   = RGB 110 118 129
$cLightGray = RGB 240 242 245
$cWhite  = RGB 255 255 255
$cDark   = RGB 31 41 55

$ppt = New-Object -ComObject PowerPoint.Application
Log "ppt created"
$ppt.WindowState = 2   # ppWindowMinimized
$ppt.DisplayAlerts = 1 # ppAlertsNone
$pres = $ppt.Presentations.Add()
Log "pres created"
$pres.PageSetup.SlideWidth = 960
$pres.PageSetup.SlideHeight = 540
$W = 960; $H = 540
$ppLayoutBlank = 12
$msoTrue = -1; $msoFalse = 0
$msoShapeRectangle = 1
$msoTextOrientationHorizontal = 1
$ppAlignLeft=1; $ppAlignCenter=2; $ppAlignRight=3

function New-Slide() {
    $idx = $pres.Slides.Count + 1
    $s = $pres.Slides.Add($idx, $ppLayoutBlank)
    $s.FollowMasterBackground = $msoFalse
    $s.Background.Fill.Solid()
    $s.Background.Fill.ForeColor.RGB = $cWhite
    return $s
}

function Add-Rect($slide,$left,$top,$width,$height,$fillRGB,$lineVisible) {
    $sh = $slide.Shapes.AddShape($msoShapeRectangle, $left, $top, $width, $height)
    $sh.Fill.Solid()
    $sh.Fill.ForeColor.RGB = $fillRGB
    if ($lineVisible) { $sh.Line.Visible = $msoTrue } else { $sh.Line.Visible = $msoFalse }
    return $sh
}

function Add-Text($slide,$left,$top,$width,$height,$text,$size,$colorRGB,$bold,$align,$fontName) {
    $tb = $slide.Shapes.AddTextbox($msoTextOrientationHorizontal,$left,$top,$width,$height)
    $tf = $tb.TextFrame
    $tf.WordWrap = $msoTrue
    $tf.TextRange.Text = $text
    $tf.TextRange.Font.Size = $size
    $tf.TextRange.Font.Color.RGB = $colorRGB
    $tf.TextRange.Font.Bold = $bold
    if ($fontName) { $tf.TextRange.Font.Name = $fontName } else { $tf.TextRange.Font.Name = "Calibri" }
    $tf.TextRange.ParagraphFormat.Alignment = $align
    $tb.TextFrame.MarginLeft = 0; $tb.TextFrame.MarginRight = 0
    $tb.TextFrame.MarginTop = 2; $tb.TextFrame.MarginBottom = 2
    return $tb
}

function Add-SlideHeader($slide,$titleText,$kicker) {
    Add-Rect $slide 0 0 $W 78 $cNavy2 $false | Out-Null
    Add-Text $slide 40 14 $($W-80) 20 $kicker 11 $cTeal $true $ppAlignLeft "Calibri" | Out-Null
    Add-Text $slide 40 32 $($W-80) 36 $titleText 24 $cWhite $true $ppAlignLeft "Calibri" | Out-Null
}

function Add-Footer($slide,$pageNum) {
    Add-Text $slide 40 $($H-30) 400 20 "Analyse RH - DataLendo | Confidentiel - usage interne" 9 $cGray $false $ppAlignLeft "Calibri" | Out-Null
    Add-Text $slide $($W-100) $($H-30) 60 20 ([string]$pageNum) 9 $cGray $false $ppAlignRight "Calibri" | Out-Null
}

function Add-StatCard($slide,$left,$top,$width,$height,$bigText,$label,$accentRGB) {
    Add-Rect $slide $left $top $width $height $cLightGray $false | Out-Null
    Add-Rect $slide $left $top 6 $height $accentRGB $false | Out-Null
    Add-Text $slide $($left+20) $($top+14) $($width-40) 46 $bigText 30 $cNavy2 $true $ppAlignLeft "Calibri" | Out-Null
    Add-Text $slide $($left+20) $($top+$height-34) $($width-40) 28 $label 11 $cDark $false $ppAlignLeft "Calibri" | Out-Null
}

function Set-ChartFonts($chart) {
    try { $chart.ChartArea.Format.TextFrame2.TextRange.Font.Name = "Calibri" } catch {}
}

# Construit un graphique a une serie (categories, valeurs) et retourne le Chart
function Add-SingleSeriesChart($slide,$left,$top,$width,$height,$chartType,$categories,$values,$seriesName) {
    $shp = $slide.Shapes.AddChart2(-1, $chartType, $left, $top, $width, $height)
    $chart = $shp.Chart
    $chart.HasTitle = $false
    $chart.HasLegend = $false
    $ser = $chart.SeriesCollection().Item(1)
    $doubleVals = [double[]]($values | ForEach-Object { [double]$_ })
    $ser.Values = $doubleVals
    $ser.XValues = [string[]]$categories
    $ser.Name = $seriesName
    try { $chart.ChartData.Workbook.Close() | Out-Null } catch {}
    Set-ChartFonts $chart
    return $chart
}

function Add-MultiSeriesChart($slide,$left,$top,$width,$height,$chartType,$categories,$seriesNames,$seriesValuesList) {
    $shp = $slide.Shapes.AddChart2(-1, $chartType, $left, $top, $width, $height)
    $chart = $shp.Chart
    $chart.HasTitle = $false
    $chart.HasLegend = $true
    $chart.Legend.Position = -4107  # xlLegendPositionBottom
    $nSeries = $seriesNames.Count
    $sc = $chart.SeriesCollection()
    while ($sc.Count -lt $nSeries) { $sc.NewSeries() | Out-Null }
    for ($k = $sc.Count; $k -gt $nSeries; $k--) { $sc.Item($k).Delete() | Out-Null }
    for ($si = 0; $si -lt $nSeries; $si++) {
        $ser = $sc.Item($si+1)
        $doubleVals = [double[]]($seriesValuesList[$si] | ForEach-Object { [double]$_ })
        $ser.Values = $doubleVals
        $ser.XValues = [string[]]$categories
        $ser.Name = $seriesNames[$si]
    }
    try { $chart.ChartData.Workbook.Close() | Out-Null } catch {}
    Set-ChartFonts $chart
    return $chart
}

Log "helpers defined"

# =====================================================================
# SLIDE 1 - TITRE
# =====================================================================
$s = New-Slide
Add-Rect $s 0 0 $W $H $cNavy2 $false | Out-Null
Add-Rect $s 0 0 10 $H $cTeal $false | Out-Null
Add-Text $s 70 190 820 30 "ANALYSE RH — DATALENDO" 16 $cTeal $true $ppAlignLeft "Calibri" | Out-Null
Add-Text $s 70 220 820 90 "Effectifs, performance et turnover" 40 $cWhite $true $ppAlignLeft "Calibri" | Out-Null
Add-Text $s 70 300 820 40 "Synthese et recommandations - Presentation a la Direction" 18 $cWhite $false $ppAlignLeft "Calibri" | Out-Null
Add-Text $s 70 460 820 24 "21 aout 2026  |  1 500 employes  -  10 departements  -  200 departs" 12 $cTeal $false $ppAlignLeft "Calibri" | Out-Null
Log "slide 1 done"

# =====================================================================
# SLIDE 2 - CONTEXTE ET METHODOLOGIE
# =====================================================================
$s = New-Slide
Add-SlideHeader $s "Contexte et methodologie" "01 — INTRODUCTION"
Add-Text $s 40 110 500 24 "Perimetre de l'analyse" 15 $cNavy2 $true $ppAlignLeft "Calibri" | Out-Null
Add-Text $s 40 140 440 200 "4 tables sources : employes, departements, performances (evaluations trimestrielles), turnover.`n`n1 500 employes actifs et partis, 10 departements, 18 000 evaluations (2022-2024), 200 departs analyses." 13 $cDark $false $ppAlignLeft "Calibri" | Out-Null
Add-Text $s 520 110 400 24 "Hypotheses cles" 15 $cNavy2 $true $ppAlignLeft "Calibri" | Out-Null
Add-Text $s 520 140 400 260 "- Date de reference : 21/08/2026`n- Salaire moyen calcule sur les employes actifs`n- Segmentation de performance en tertiles (data-driven)`n- « 3 derniers trimestres » = dernieres donnees disponibles (2024)" 13 $cDark $false $ppAlignLeft "Calibri" | Out-Null
Add-Footer $s 2
Log "slide 2 done"

# =====================================================================
# SLIDE 3 - VUE D'ENSEMBLE
# =====================================================================
$s = New-Slide
Add-SlideHeader $s "Vue d'ensemble des effectifs" "02 — EFFECTIFS"
$cardW = 210; $gap = 20; $x0 = 40; $y0 = 130; $cardH = 150
Add-StatCard $s $x0 $y0 $cardW $cardH "1 300" "Employes actifs sur 1 500 (86,7 %)" $cTeal
Add-StatCard $s ($x0+1*($cardW+$gap)) $y0 $cardW $cardH "24" "Departs sur les 12 derniers mois" $cAmber
Add-StatCard $s ($x0+2*($cardW+$gap)) $y0 $cardW $cardH "696" "Employes avec + de 5 ans d'anciennete (46 %)" $cNavy2
Add-StatCard $s ($x0+3*($cardW+$gap)) $y0 $cardW $cardH "74,5 / 100" "Score de performance moyen global" $cTeal
Add-Text $s 40 310 880 90 "L'effectif est globalement stable : la majorite des employes (86,7 %) est toujours en poste, et pres d'un employe sur deux depasse 5 ans d'anciennete. Le rythme de depart recent est nettement plus faible que le taux de turnover historique cumule (13,3 % sur l'ensemble de la periode)." 13 $cDark $false $ppAlignLeft "Calibri" | Out-Null
Add-Footer $s 3
Log "slide 3 done"

# =====================================================================
# SLIDE 4 - TURNOVER PAR DEPARTEMENT
# =====================================================================
$s = New-Slide
Add-SlideHeader $s "Turnover par departement" "03 — TURNOVER"
$deptsTurnover = @("Ventes","Ressources Humaines","Finance","Service Client","Marketing","Data & Analytics","Informatique","Juridique","Operations","Direction Generale")
$turnoverVals  = @(10.1,11.0,11.5,11.8,13.3,13.8,14.5,14.9,15.3,17.7)
$chart = Add-SingleSeriesChart $s 40 110 620 380 57 $deptsTurnover $turnoverVals "Taux de turnover (%)"
$series = $chart.SeriesCollection().Item(1)
$series.HasDataLabels = $true
$series.DataLabels().NumberFormat = "0.0"
$series.DataLabels().Font.Size = 10
for ($i=1; $i -le 10; $i++) {
    $pt = $series.Points().Item($i)
    $pt.Format.Fill.Solid()
    if ($i -ge 8) { $pt.Format.Fill.ForeColor.RGB = $cRed }
    else { $pt.Format.Fill.ForeColor.RGB = $cNavy2 }
}
try { $chart.Axes(1).TickLabels.Font.Size = 11 } catch {}
try { $chart.Axes(2).TickLabels.Font.Size = 10 } catch {}
Add-Text $s 690 120 240 30 "3 departements a risque" 14 $cRed $true $ppAlignLeft "Calibri" | Out-Null
Add-Text $s 690 155 240 320 "Direction Generale (17,7 %), Operations (15,3 %) et Juridique (14,9 %) concentrent le turnover le plus eleve.`n`nEcart de 7,6 points avec Ventes, le departement le plus stable (10,1 %).`n`nUn probleme cible, pas generalise a l'ensemble de l'organisation." 12 $cDark $false $ppAlignLeft "Calibri" | Out-Null
Add-Footer $s 4
Log "slide 4 done"

# =====================================================================
# SLIDE 5 - ZOOM DEPARTEMENTS A RISQUE
# =====================================================================
$s = New-Slide
Add-SlideHeader $s "Zoom : departements a surveiller" "03 — TURNOVER"
Add-StatCard $s 40 130 280 160 "17,7 %" "Direction Generale — turnover le plus eleve (23 departs / 130)" $cRed
Add-StatCard $s 340 130 280 160 "15,3 %" "Operations — 23 departs sur 150 employes" $cRed
Add-StatCard $s 640 130 280 160 "14,9 %" "Juridique — 24 departs sur 161 employes, + budget depasse de 61,5 %" $cRed
Add-Text $s 40 320 880 130 "Ces 3 departements cumulent a la fois un turnover eleve et, pour le Juridique, un depassement budgetaire important. Une revue prioritaire est recommandee : entretiens de depart cibles, analyse des motifs (volontaire/involontaire) et verification de la charge de travail managerial." 13 $cDark $false $ppAlignLeft "Calibri" | Out-Null
Add-Footer $s 5
Log "slide 5 done"

# =====================================================================
# SLIDE 6 - REMUNERATION PAR DEPARTEMENT
# =====================================================================
$s = New-Slide
Add-SlideHeader $s "Remuneration par departement" "04 — REMUNERATION"
$deptsSalaire = @("Marketing","Operations","Data & Analytics","Ressources Humaines","Ventes","Informatique","Juridique","Service Client","Direction Generale","Finance")
$salaireVals  = @(2691,2711,2753,2884,2927,2951,3006,3046,3086,3113)
$chart2 = Add-SingleSeriesChart $s 40 110 880 380 51 $deptsSalaire $salaireVals "Salaire moyen (EUR)"
$series2 = $chart2.SeriesCollection().Item(1)
$series2.HasDataLabels = $true
$series2.DataLabels().NumberFormat = "#,##0"
$series2.DataLabels().Font.Size = 9
$series2.Format.Fill.Solid()
$series2.Format.Fill.ForeColor.RGB = $cTeal
try { $chart2.Axes(1).TickLabels.Font.Size = 10 } catch {}
try { $chart2.Axes(2).TickLabels.Font.Size = 10 } catch {}
Add-Footer $s 6
Log "slide 6 done"

# =====================================================================
# SLIDE 7 - ALERTE BUDGETAIRE
# =====================================================================
$s = New-Slide
Add-SlideHeader $s "Alerte budgetaire : budget vs masse salariale" "04 — REMUNERATION"
$deptsBudget = @("Juridique","Ressources Humaines","Informatique","Service Client","Direction Generale","Marketing","Data & Analytics","Ventes","Finance","Operations")
$budgetVals  = @(254886,321958,331932,310268,337337,459178,565838,844167,871155,932180)
$masseVals   = @(411762,421077,401385,365554,330193,349887,360684,418509,382902,344333)
$chart3 = Add-MultiSeriesChart $s 40 115 880 340 51 $deptsBudget @("Budget alloue","Masse salariale (actifs)") @($budgetVals,$masseVals)
$s3a = $chart3.SeriesCollection().Item(1); $s3a.Format.Fill.Solid(); $s3a.Format.Fill.ForeColor.RGB = $cLightGray; $s3a.Format.Line.ForeColor.RGB = $cGray
$s3b = $chart3.SeriesCollection().Item(2); $s3b.Format.Fill.Solid(); $s3b.Format.Fill.ForeColor.RGB = $cRed
try { $chart3.Axes(1).TickLabels.Font.Size = 9 } catch {}
try { $chart3.Axes(2).TickLabels.Font.Size = 9 } catch {}
try { $chart3.Legend.Font.Size = 10 } catch {}
Add-Text $s 40 465 880 60 "4 departements DEPASSENT leur budget (Juridique +61,5 %, RH +30,8 %, Informatique +20,9 %, Service Client +17,8 %) pendant que d'autres disposent d'une large marge inutilisee (Operations, Finance, Ventes)." 12 $cDark $true $ppAlignLeft "Calibri" | Out-Null
Add-Footer $s 7
Log "slide 7 done"

# =====================================================================
# SLIDE 8 - PERFORMANCE PAR DEPARTEMENT
# =====================================================================
$s = New-Slide
Add-SlideHeader $s "Performance moyenne par departement" "05 — PERFORMANCE"
$deptsPerf = @("Marketing","Informatique","Direction Generale","Ventes","Juridique","Ressources Humaines","Finance","Data & Analytics","Service Client","Operations")
$perfVals  = @(73.8,74.2,74.4,74.4,74.5,74.5,74.6,74.7,74.7,74.9)
$chart4 = Add-SingleSeriesChart $s 40 110 620 380 51 $deptsPerf $perfVals "Score moyen (/100)"
$series4 = $chart4.SeriesCollection().Item(1)
$series4.Format.Fill.Solid(); $series4.Format.Fill.ForeColor.RGB = $cNavy2
try { $chart4.Axes(2).MinimumScale = 0; $chart4.Axes(2).MaximumScale = 100 } catch {}
try { $chart4.Axes(1).TickLabels.Font.Size = 10 } catch {}
try { $chart4.Axes(2).TickLabels.Font.Size = 10 } catch {}
Add-Text $s 690 120 240 30 "Lecture" 14 $cNavy2 $true $ppAlignLeft "Calibri" | Out-Null
Add-Text $s 690 155 240 300 "Echelle 0-100 volontairement conservee : l'ecart entre le meilleur (Operations, 74,9) et le plus faible (Marketing, 73,8) departement est inferieur a 1,2 point.`n`nLa performance n'est pas un facteur differenciant entre departements." 12 $cDark $false $ppAlignLeft "Calibri" | Out-Null
Add-Footer $s 8
Log "slide 8 done"

# =====================================================================
# SLIDE 9 - SEGMENTATION PERFORMANCE
# =====================================================================
$s = New-Slide
Add-SlideHeader $s "Segmentation de la performance" "05 — PERFORMANCE"
Add-StatCard $s 40 130 280 150 "500" "Faible — score entre 59,4 et 72,8" $cRed
Add-StatCard $s 340 130 280 150 "500" "Moyen — score entre 72,8 et 76,3" $cAmber
Add-StatCard $s 640 130 280 150 "500" "Eleve — score entre 76,3 et 87,8" $cTeal
Add-Text $s 40 310 880 130 "Segmentation en tertiles (methode NTILE, sans seuil arbitraire) : 3 groupes egaux de 500 employes. Couverture du feedback : 100 % des employes actifs ont recu au moins une evaluation en 2024. Meilleur performeur recent : employe #493 (Direction Generale, score 98,3). Performeur le plus faible sur l'historique complet : employe #1309 (Informatique, score 59,4)." 12 $cDark $false $ppAlignLeft "Calibri" | Out-Null
Add-Footer $s 9
Log "slide 9 done"

# =====================================================================
# SLIDE 10 - RETENTION PAR COHORTE
# =====================================================================
$s = New-Slide
Add-SlideHeader $s "Retention par cohorte d'embauche" "06 — RETENTION"
$cohortes = @("2019","2020","2021","2022","2023")
$retentionVals = @(87.5,85.4,88.5,85.5,86.3)
$chart5 = Add-SingleSeriesChart $s 40 110 620 380 4 $cohortes $retentionVals "Taux de retention (%)"
$series5 = $chart5.SeriesCollection().Item(1)
$series5.Format.Line.ForeColor.RGB = $cTeal
$series5.Format.Line.Weight = 3
$series5.HasDataLabels = $true
$series5.DataLabels().NumberFormat = "0.0"
$series5.DataLabels().Font.Size = 10
try { $chart5.Axes(2).MinimumScale = 75; $chart5.Axes(2).MaximumScale = 95 } catch {}
try { $chart5.Axes(1).TickLabels.Font.Size = 11 } catch {}
try { $chart5.Axes(2).TickLabels.Font.Size = 10 } catch {}
Add-Text $s 690 120 240 30 "Lecture" 14 $cNavy2 $true $ppAlignLeft "Calibri" | Out-Null
Add-Text $s 690 155 240 300 "La retention reste stable dans le temps (85-89 %), sans degradation ni amelioration nette au fil des cohortes recentes.`n`nAucune cohorte n'indique de crise de retention particuliere." 12 $cDark $false $ppAlignLeft "Calibri" | Out-Null
Add-Footer $s 10
Log "slide 10 done"

# =====================================================================
# SLIDE 11 - NATURE DES DEPARTS
# =====================================================================
$s = New-Slide
Add-SlideHeader $s "Nature des departs" "07 — DEPARTS"
$typesDepart = @("Involontaire","Volontaire")
$departVals = @(50.5,49.5)
$chart6 = Add-SingleSeriesChart $s 60 120 420 360 5 $typesDepart $departVals "Proportion"
$chart6.HasLegend = $true
$chart6.Legend.Position = -4152  # xlLegendPositionRight
$chart6.Legend.Font.Size = 12
$series6 = $chart6.SeriesCollection().Item(1)
$series6.HasDataLabels = $true
$series6.DataLabels().NumberFormat = "0.0""%"""
$series6.DataLabels().Font.Size = 12
$series6.DataLabels().Font.Color = $cWhite
$pt1 = $series6.Points().Item(1); $pt1.Format.Fill.Solid(); $pt1.Format.Fill.ForeColor.RGB = $cNavy2
$pt2 = $series6.Points().Item(2); $pt2.Format.Fill.Solid(); $pt2.Format.Fill.ForeColor.RGB = $cTeal
Add-Text $s 540 140 380 260 "Les departs se repartissent presque a 50/50 entre volontaires et involontaires.`n`nCe n'est ni une fuite massive de talents, ni une politique de licenciement dominante : les deux dynamiques pesent autant l'une que l'autre.`n`nRecommandation : croiser ce partage avec le niveau de performance et le departement pour distinguer perte de talents et gestion de la performance." 13 $cDark $false $ppAlignLeft "Calibri" | Out-Null
Add-Footer $s 11
Log "slide 11 done"

# =====================================================================
# SLIDE 12 - RECOMMANDATIONS
# =====================================================================
$s = New-Slide
Add-SlideHeader $s "Recommandations RH" "08 — RECOMMANDATIONS"
$recos = @(
    "Auditer le budget des 4 departements en depassement (Juridique, RH, Informatique, Service Client) et rediriger les marges inutilisees (Operations, Finance, Ventes).",
    "Investiguer le turnover eleve en Direction Generale, Operations et Juridique via des entretiens de depart cibles.",
    "Deployer des plans de developpement individuels pour le segment « Faible performance » (500 employes).",
    "Revoir la politique salariale de Marketing et Operations, les moins bien remuneres et parmi les plus touches par le turnover.",
    "Croiser departs volontaires/involontaires avec performance et departement pour distinguer perte de talents et gestion de la performance.",
    "Capitaliser sur la stabilite de la retention (85-89 %) et la couverture complete du feedback (100 % en 2024)."
)
$y = 115
for ($i=0; $i -lt $recos.Count; $i++) {
    Add-Rect $s 40 ($y+4) 30 30 $cTeal $false | Out-Null
    Add-Text $s 40 ($y+4) 30 30 ([string]($i+1)) 14 $cWhite $true $ppAlignCenter "Calibri" | Out-Null
    Add-Text $s 85 $y 830 40 $recos[$i] 13 $cDark $false $ppAlignLeft "Calibri" | Out-Null
    $y += 62
}
Add-Footer $s 12
Log "slide 12 done"

# =====================================================================
# SLIDE 13 - SYNTHESE / PROCHAINES ETAPES
# =====================================================================
$s = New-Slide
Add-SlideHeader $s "Synthese et prochaines etapes" "09 — CONCLUSION"
Add-Text $s 40 110 420 26 "Points forts a capitaliser" 15 $cTeal $true $ppAlignLeft "Calibri" | Out-Null
Add-Text $s 40 140 420 220 "- Effectif stable (86,7 % actifs)`n- Retention constante par cohorte (85-89 %)`n- Couverture du feedback a 100 % en 2024`n- Performance homogene entre departements" 13 $cDark $false $ppAlignLeft "Calibri" | Out-Null
Add-Text $s 500 110 420 26 "Points d'attention prioritaires" 15 $cRed $true $ppAlignLeft "Calibri" | Out-Null
Add-Text $s 500 140 420 220 "- Turnover eleve : Direction Generale, Operations, Juridique`n- Depassements budgetaires : 4 departements`n- 500 employes en segment « Faible performance »`n- Retribution la plus faible : Marketing, Operations" 13 $cDark $false $ppAlignLeft "Calibri" | Out-Null
Add-Rect $s 40 380 880 100 $cLightGray $false | Out-Null
Add-Text $s 60 395 840 70 "Prochaine etape proposee : atelier de restitution avec les managers des 3 departements a risque, suivi d'un plan d'action budgetaire et RH d'ici la fin du trimestre." 13 $cNavy2 $true $ppAlignLeft "Calibri" | Out-Null
Add-Footer $s 13
Log "slide 13 done"

# =====================================================================
# SLIDE 14 - MERCI
# =====================================================================
$s = New-Slide
Add-Rect $s 0 0 $W $H $cNavy2 $false | Out-Null
Add-Rect $s 0 0 10 $H $cTeal $false | Out-Null
Add-Text $s 70 220 820 60 "Merci" 40 $cWhite $true $ppAlignLeft "Calibri" | Out-Null
Add-Text $s 70 290 820 30 "Questions et discussion" 16 $cTeal $false $ppAlignLeft "Calibri" | Out-Null
Add-Text $s 70 460 820 24 "Analyse RH DataLendo - Document confidentiel, usage interne" 11 $cGray $false $ppAlignLeft "Calibri" | Out-Null
Log "slide 14 done"

$pres.SaveAs($outPath)
Log "final save"
$pres.Close()
$ppt.Quit()
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($ppt) | Out-Null
Write-Output "OK: $outPath"
