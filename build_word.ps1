# Génère INSIGHTS.docx (Word natif) à partir des résultats de l'analyse RH DataLendo.
$ErrorActionPreference = "Stop"
$projectDir = "C:\Users\Rebecca\Desktop\Projet RH DataLendo"
$outPath = "C:\Users\Rebecca\AppData\Local\Temp\claude\c--Users-Rebecca-Desktop-Projet-RH-DataLendo\55cec2ec-5815-4518-be29-32e01ac14a65\scratchpad\INSIGHTS.docx"
$logPath = Join-Path $projectDir "build_word_log.txt"
Remove-Item $logPath -ErrorAction SilentlyContinue
function Log($msg) { Add-Content -Path $logPath -Value ("$(Get-Date -Format 'HH:mm:ss.fff') $msg") }
Log "script start"

$word = New-Object -ComObject Word.Application
Log "word created"
$word.Visible = $false
$word.DisplayAlerts = 0        # wdAlertsNone: suppress any prompt/dialog
$word.AutomationSecurity = 3   # msoAutomationSecurityForceDisable
$doc = $word.Documents.Add()
Log "doc created"

$NAVY  = 2570655   # BGR for RGB(31,56,100)  -> Word colors are BGR longs
$TEAL  = 9885742   # RGB(46,158,150) as BGR
$GRAY  = 6579300
$RED   = 2775171   # RGB(192,57,43) as BGR approx

function BGR($r,$g,$b) { return $b*65536 + $g*256 + $r }

$cNavy = BGR 31 56 100
$cTeal = BGR 46 158 150
$cGray = BGR 90 90 90
$cRed  = BGR 192 57 43
$cBlack = BGR 20 20 20

$sel = $word.Selection

function Add-Title($text) {
    $sel.Style = "Title"
    $sel.Font.Color = $cNavy
    $sel.TypeText($text)
    $sel.TypeParagraph()
}
function Add-Subtitle($text) {
    $sel.Style = "Subtitle"
    $sel.Font.Color = $cGray
    $sel.TypeText($text)
    $sel.TypeParagraph()
}
function Add-H1($text) {
    $sel.Style = "Heading 1"
    $sel.Font.Color = $cNavy
    $sel.TypeText($text)
    $sel.TypeParagraph()
}
function Add-H2($text) {
    $sel.Style = "Heading 2"
    $sel.Font.Color = $cTeal
    $sel.TypeText($text)
    $sel.TypeParagraph()
}
function Add-Body($text) {
    $sel.Style = "Normal"
    $sel.Font.Color = $cBlack
    $sel.Font.Size = 11
    $sel.TypeText($text)
    $sel.TypeParagraph()
}
function Add-Bullet($text) {
    $sel.Style = "List Bullet"
    $sel.Font.Color = $cBlack
    $sel.Font.Size = 11
    $sel.TypeText($text)
    $sel.TypeParagraph()
}
function Add-Table($headers, $rows) {
    $nCols = $headers.Count
    $nRows = $rows.Count + 1
    $tblRange = $sel.Range
    $tbl = $doc.Tables.Add($tblRange, $nRows, $nCols)
    $tbl.Borders.InsideLineStyle = 1   # wdLineStyleSingle
    $tbl.Borders.OutsideLineStyle = 1
    $tbl.Borders.InsideColor = 6579300
    $tbl.Borders.OutsideColor = 6579300
    $tbl.Range.Font.Name = "Calibri"
    for ($c = 0; $c -lt $nCols; $c++) {
        $cell = $tbl.Cell(1, $c+1)
        $cell.Range.Text = $headers[$c]
        $cell.Range.Bold = $true
        $cell.Range.Shading.BackgroundPatternColor = $cNavy
        $cell.Range.Font.Color = 16777215  # white
        $cell.Range.Font.Size = 10
    }
    for ($r = 0; $r -lt $rows.Count; $r++) {
        for ($c = 0; $c -lt $nCols; $c++) {
            $cell = $tbl.Cell($r+2, $c+1)
            $cell.Range.Text = [string]$rows[$r][$c]
            $cell.Range.Font.Size = 10
        }
    }
    $word.Selection.EndKey(6) | Out-Null   # wdStory = 6, move to end of doc
    $word.Selection.TypeParagraph()
    Log "  table done ($nRows x $nCols)"
}

# ================= PAGE DE GARDE =================
Log "page de garde start"
$sel.Font.Size = 30
Add-Title "Analyse RH — DataLendo"
$sel.Font.Size = 16
Add-Subtitle "Effectifs, performance et turnover — Synthèse et recommandations"
$sel.Style = "Normal"
$sel.Font.Size = 11
$sel.Font.Color = $cGray
$sel.TypeText("Document préparé pour la Direction`rDate : 21 août 2026`rPérimètre : 1 500 employés, 10 départements, 18 000 évaluations trimestrielles (2022-2024), 200 départs")
$sel.TypeParagraph()
$sel.InsertBreak(7) | Out-Null  # wdPageBreak = 7

# ================= 1. VUE D'ENSEMBLE =================
Log "section 1 vue ensemble start"
Add-H1 "1. Vue d'ensemble des effectifs"
Add-Body "L'effectif est globalement stable : la majorité des employes (86,7 %) est toujours en poste, et pres d'un employe sur deux depasse 5 ans d'anciennete. Le rythme de depart recent est nettement plus faible que le taux de turnover historique cumule."
Add-Table @("Indicateur","Valeur") @(
    @("Employés actifs", "1 300 / 1 500 (86,7 %)"),
    @("Départs sur les 12 derniers mois", "24"),
    @("Employés avec plus de 5 ans d'ancienneté", "696 (46,4 %)"),
    @("Ancienneté moyenne", "≈ 4,8 ans"),
    @("Score de performance moyen global", "74,5 / 100")
)

# ================= 2. TURNOVER =================
Log "section 2 turnover start"
Add-H1 "2. Turnover par département"
Add-Body "La Direction Generale, les Operations et le Juridique affichent le turnover le plus eleve (15-18 %), contre 10-11 % pour Ventes et RH. Ecart de 7,6 points entre le departement le plus touche et le moins touche : un probleme concentre sur 3 departements, pas generalise."
Add-Table @("Département","Effectif total","Départs","Taux de turnover") @(
    @("Direction Générale","130","23","17,7 %"),
    @("Opérations","150","23","15,3 %"),
    @("Juridique","161","24","14,9 %"),
    @("Informatique","159","23","14,5 %"),
    @("Data & Analytics","152","21","13,8 %"),
    @("Marketing","150","20","13,3 %"),
    @("Service Client","136","16","11,8 %"),
    @("Finance","139","16","11,5 %"),
    @("Ressources Humaines","164","18","11,0 %"),
    @("Ventes","159","16","10,1 %")
)

# ================= 3. REMUNERATION =================
Log "section 3 remuneration start"
Add-H1 "3. Rémunération"
Add-Body "Salaire moyen des employes actifs : de 2 691 EUR (Marketing) a 3 113 EUR (Finance), soit un ecart de 15 %."
Add-Table @("Département","Salaire moyen (actifs)") @(
    @("Finance","3 113 €"),
    @("Direction Générale","3 086 €"),
    @("Service Client","3 046 €"),
    @("Juridique","3 006 €"),
    @("Informatique","2 951 €"),
    @("Ventes","2 927 €"),
    @("Ressources Humaines","2 884 €"),
    @("Data & Analytics","2 753 €"),
    @("Opérations","2 711 €"),
    @("Marketing","2 691 €")
)
Add-H2 "Alerte budgétaire"
Add-Body "En comparant le budget departemental a la masse salariale reelle, 4 departements DEPASSENT leur budget alloue, tandis que d'autres (Operations, Finance, Ventes) disposent d'une marge tres large et inutilisee. L'allocation budgetaire actuelle semble deconnectee du cout reel des effectifs."
Add-Table @("Département","Budget alloué","Masse salariale (actifs)","Écart") @(
    @("Juridique","254 886 €","411 762 €","+61,5 %"),
    @("Ressources Humaines","321 958 €","421 077 €","+30,8 %"),
    @("Informatique","331 932 €","401 385 €","+20,9 %"),
    @("Service Client","310 268 €","365 554 €","+17,8 %"),
    @("Direction Générale","337 337 €","330 193 €","-2,1 %"),
    @("Marketing","459 178 €","349 887 €","-23,8 %"),
    @("Data & Analytics","565 838 €","360 684 €","-36,3 %"),
    @("Ventes","844 167 €","418 509 €","-50,4 %"),
    @("Finance","871 155 €","382 902 €","-56,0 %"),
    @("Opérations","932 180 €","344 333 €","-63,0 %")
)

# ================= 4. PERFORMANCE =================
Log "section 4 performance start"
Add-H1 "4. Performance"
Add-Body "Le score moyen par departement varie tres peu (73,8 a 74,9 sur 100) : la performance n'est pas un facteur differenciant entre departements. Segmentation en tertiles (data-driven, sans seuil arbitraire) :"
Add-Table @("Niveau","Effectif","Plage de score") @(
    @("Faible","500","59,4 – 72,8"),
    @("Moyen","500","72,8 – 76,3"),
    @("Élevé","500","76,3 – 87,8")
)
Add-Body "Couverture du feedback : 100 % des employes actifs ont recu au moins une evaluation en 2024 (derniere annee disponible) — le processus d'evaluation trimestriel est bien applique."
Add-Bullet "Meilleur performeur récent (3 derniers trimestres) : employé #493, Direction Générale, score 98,3"
Add-Bullet "Performeur le plus faible (historique complet, 12 évaluations) : employé #1309, Informatique, score 59,4 — sous-performance chronique"

# ================= 5. RETENTION PAR COHORTE =================
Log "section 5 retention start"
Add-H1 "5. Rétention par cohorte d'embauche"
Add-Body "La retention est stable dans le temps (85-89 %), sans degradation ni amelioration nette au fil des cohortes recentes."
Add-Table @("Cohorte","Effectif","Toujours actifs","Taux de rétention") @(
    @("2019","280","245","87,5 %"),
    @("2020","288","246","85,4 %"),
    @("2021","331","293","88,5 %"),
    @("2022","317","271","85,5 %"),
    @("2023","284","245","86,3 %")
)

# ================= 6. RECRUTEMENT ET DEPARTS =================
Log "section 6 recrutement start"
Add-H1 "6. Recrutement et nature des départs"
Add-Body "Ressources Humaines, Juridique, Ventes et Informatique recrutent le plus (volume cumule 2019-2023). Les departs se repartissent presque a 50/50 entre volontaires et involontaires (50,5 % vs 49,5 %) : ni fuite massive de talents, ni politique de licenciement dominante."
Add-Table @("Type de départ","Nombre","Proportion") @(
    @("Involontaire","101","50,5 %"),
    @("Volontaire","99","49,5 %")
)

# ================= 7. RECOMMANDATIONS =================
Log "section 7 recommandations start"
Add-H1 "7. Recommandations RH"
Add-Bullet "Auditer le budget des 4 départements en dépassement (Juridique, RH, Informatique, Service Client) et rééquilibrer l'allocation globale au regard des larges marges inutilisées ailleurs (Opérations, Finance, Ventes)."
Add-Bullet "Investiguer les causes du turnover élevé en Direction Générale, Opérations et Juridique (15-18 %) via des entretiens de départ ciblés, croisés avec le type de départ."
Add-Bullet "Mettre en place des plans de développement individuels pour le segment « Faible performance » (500 employés), en priorité sur les cas de sous-performance chronique."
Add-Bullet "Revoir la politique salariale de Marketing et Opérations, les deux départements les moins bien rémunérés et parmi les plus touchés par le turnover."
Add-Bullet "Croiser départs volontaires/involontaires avec le niveau de performance et le département pour distinguer perte de talents et gestion de la performance."
Add-Bullet "Capitaliser sur la stabilité de la rétention par cohorte (85-89 %) et la couverture complète du feedback (100 % en 2024) : deux points forts du processus RH actuel à maintenir."

# ================= 8. METHODOLOGIE =================
Log "section 8 methodo start"
Add-H1 "8. Méthodologie et hypothèses"
Add-Bullet "Date de référence des calculs : 21/08/2026 (fixée pour la reproductibilité des résultats)."
Add-Bullet "« 12 derniers mois » et anciennetés calculés par rapport à cette date de référence."
Add-Bullet "« 3 derniers trimestres » (top performeurs) : les 3 dernières dates d'évaluation disponibles dans les données (2024-04 à 2024-10)."
Add-Bullet "Salaire moyen par département calculé sur les employés actifs uniquement."
Add-Bullet "Segmentation de performance : tertiles calculés par NTILE(3) sur le score moyen de chaque employé, approche data-driven sans seuil arbitraire."
Add-Bullet "Détail complet des 15 requêtes SQL et de la méthodologie : voir README.md et sql/ dans le dépôt du projet."

Log "about to save"
$doc.SaveAs2($outPath, 16)  # 16 = wdFormatDocumentDefault (.docx)
Log "saved"
$doc.Close()
Log "closed"
$word.Quit()
Log "quit"
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($word) | Out-Null
Write-Output "OK: $outPath"
