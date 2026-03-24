$inputCsv = "d:\hocmai\hmo_cv\data_cv.csv"
$outputCsv = "d:\hocmai\hmo_cv\data_cv_new_latex.csv"
$cvFolder = "d:\hocmai\hmo_cv\PDF_CVs"
$texFolder = "d:\hocmai\hmo_cv\TEX_files"
$imgFolder = "d:\hocmai\hmo_cv\Images"
$wordFolder = "d:\hocmai\hmo_cv\Word_CVs"

if (-Not (Test-Path $cvFolder)) { New-Item -ItemType Directory -Path $cvFolder | Out-Null }
if (-Not (Test-Path $texFolder)) { New-Item -ItemType Directory -Path $texFolder | Out-Null }
if (-Not (Test-Path $imgFolder)) { New-Item -ItemType Directory -Path $imgFolder | Out-Null }
if (-Not (Test-Path $wordFolder)) { New-Item -ItemType Directory -Path $wordFolder | Out-Null }

$data = Import-Csv -Path $inputCsv -Encoding UTF8
if ($data.Count -eq 0) { exit }

$headers = ($data[0].PSObject.Properties | Select-Object -ExpandProperty Name)

function Escape-Latex {
    param([string]$text)
    if ([string]::IsNullOrWhiteSpace($text)) { return "" }
    $text = $text.Replace('\', '\textbackslash{}').Replace('&', '\&').Replace('%', '\%').Replace('$', '\$')
    $text = $text.Replace('#', '\#').Replace('_', '\_').Replace('{', '\{').Replace('}', '\}')
    $text = $text.Replace('~', '\textasciitilde{}').Replace('^', '\textasciicircum{}').Replace('"', '''')
    $text = $text.Replace("`r`n", "\newline ").Replace("`n", "\newline ")
    return $text.Trim()
}

function Escape-Html {
    param([string]$text)
    if ([string]::IsNullOrWhiteSpace($text)) { return "" }
    $text = $text.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;")
    return $text.Replace("`r`n", "<br/>").Replace("`n", "<br/>").Trim()
}

function Is-ValidField {
    param([string]$val)
    if ([string]::IsNullOrWhiteSpace($val)) { return $false }
    $v = $val.Trim()
    if ($v -eq "-" -or $v -match "^[-]+$" -or $v -match "(?i)^Pending$") { return $false }
    return $true
}

function Get-Avatar {
    param([string]$teacherUrl, [string]$gdriveUrl, [string]$outPath)
    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
    if (-Not [string]::IsNullOrWhiteSpace($teacherUrl) -and $teacherUrl -match "^http" -and $teacherUrl -notmatch "giao-vien-noi-tieng\.html") {
        try {
            $html = (Invoke-WebRequest -Uri $teacherUrl -UseBasicParsing -TimeoutSec 10).Content
            $matches = [regex]::Matches($html, '<img[^>]+src=["'']([^"'']+)["''][^>]*>')
            foreach ($m in $matches) {
                $src = $m.Groups[1].Value
                if ($src -match "\.(png|jpg|jpeg)$" -and $src -notmatch "theme|footer|congthuong|loader|facebook|doubleclick") {
                    if ($src -match "^\/") { $src = "https://hocmai.vn" + $src }
                    Invoke-WebRequest -Uri $src -OutFile $outPath -UseBasicParsing -TimeoutSec 15
                    if ((Get-Item $outPath).length -gt 1024) { return $true } else { Remove-Item $outPath -Force -ErrorAction SilentlyContinue }
                }
            }
        } catch { }
    }
    if (-Not [string]::IsNullOrWhiteSpace($gdriveUrl) -and ($gdriveUrl -match 'id=([a-zA-Z0-9_-]+)' -or $gdriveUrl -match '/d/([a-zA-Z0-9_-]+)')) {
        $id = $Matches[1]
        try {
            $dlUrl = "https://drive.google.com/uc?id=$id&export=download"
            Invoke-WebRequest -Uri $dlUrl -OutFile $outPath -UseBasicParsing -TimeoutSec 15
            if ((Get-Item $outPath).length -gt 1024) { return $true } else { Remove-Item $outPath -Force -ErrorAction SilentlyContinue }
        } catch { }
    }
    return $false
}

# Use Unicode (UTF-16 LE) for Word output as it's the most robust for Word+UTF-8
$utf8Bom = New-Object -TypeName System.Text.UTF8Encoding -ArgumentList $true
$utf8NoBom = New-Object -TypeName System.Text.UTF8Encoding -ArgumentList $false

$newData = @()
$jobs = @()
$maxConcurrent = 8

# Using literal char concatenation for static strings to avoid encoding issues in script reading
$txtNgaySinh = "Ng" + [char]0x00E0 + "y sinh"
$txtDienThoai = [char]0x0110 + "i" + [char]0x1EC7 + "n tho" + [char]0x1EA1 + "i"
$txtDiaChi = [char]0x0110 + [char]0x1ECB + "a ch" + [char]0x1EC9
$txtMarriage = "T" + [char]0x00EC + "nh tr" + [char]0x1EA1 + "ng h" + [char]0x00F4 + "n nh" + [char]0x00E2 + "n"
$txtGioiThieu = "Gi" + [char]0x1edbi + " thi" + [char]0x1ec7 + "u b" + [char]0x1ea3 + "n th" + [char]0x00e2 + "n"
$txtHocHam = "H" + [char]0x1ecd + "c h" + [char]0x00e0 + "m - h" + [char]0x1ecd + "c v" + [char]0x1ecb
$txtHocVan = "H" + [char]0x1ecd + "c v" + [char]0x1ea5 + "n & Ch" + [char]0x1ee9 + "ng ch" + [char]0x1ec9
$txtTruongTotNghiep = "Tr" + [char]0x01b0 + [char]0x1edd + "ng t" + [char]0x1ed1 + "t nghi" + [char]0x1ec7 + "p"
$txtChungChi = "Ch" + [char]0x1ee9 + "ng ch" + [char]0x1ec9 + " nghi" + [char]0x1ec7 + "p v" + [char]0x1ee5
$txtKinhNghiem = "Kinh nghi" + [char]0x1ec7 + "m giá" + [char]0x1ea3 + "ng d" + [char]0x1ea1 + "y & C" + [char]0x00f4 + "ng t" + [char]0x00e1 + "c"
$txtMonGiangDay = "M" + [char]0x00f4 + "n giá" + [char]0x1ea3 + "ng d" + [char]0x1ea1 + "y"
$txtQuaTrinh = "Qu" + [char]0x00e1 + " tr" + [char]0x00ec + "nh c" + [char]0x00f4 + "ng t" + [char]0x00e1 + "c"
$txtKyNang = "Ph" + [char]0x01b0 + [char]0x01a1 + "ng ph" + [char]0x00e1 + "p & Quan " + [char]0x0111 + "i" + [char]0x1ec3 + "m giáo d" + [char]0x1ee5 + "c"
$txtMethod = "Phong c" + [char]0x00e1 + "ch / Ph" + [char]0x01b0 + [char]0x01a1 + "ng ph" + [char]0x00e1 + "p giá" + [char]0x1ea3 + "ng d" + [char]0x1ea1 + "y"
$txtPhilosophy = "Quan " + [char]0x0111 + "i" + [char]0x1ec3 + "m giáo d" + [char]0x1ee5 + "c / giá" + [char]0x1ea3 + "ng d" + [char]0x1ea1 + "y"
$txtTarget = [char]0x0110 + [char]0x1ecb + "nh h" + [char]0x01b0 + [char]0x1edb + "ng và mong mu" + [char]0x1ed1 + "n h" + [char]0x1ee3 + "p tác"
$txtThanhTich = "Th" + [char]0x00e0 + "nh t" + [char]0x00ed + "ch & C" + [char]0x1ed1 + "ng hi" + [char]0x1ebf + "n"
$txtNoiBat = "Th" + [char]0x00e0 + "nh t" + [char]0x00ed + "ch n" + [char]0x1ed3 + "i b" + [char]0x1ead + "t"
$txtSach = "Sách " + [char]0x0111 + "ã xu" + [char]0x1ea5 + "t b" + [char]0x1ea3 + "n / Bài vi" + [char]0x1ebf + "t khoa h" + [char]0x1ecd + "c"
$txtTruyenThong = "Truy" + [char]0x1ec1 + "n thông tham kh" + [char]0x1ea3 + "o"
$txtLienKet = "Thông tin b" + [char]0x1ed5 + " sung & Liên k" + [char]0x1ebf + "t"
$txtSoThich = "S" + [char]0x1edf + " thích"

foreach ($row in $data) {
    if ($row.'Tên tra soát' -eq "#REF!") { continue }
    $name = $row.$($headers[2]); $dob = $row.$($headers[3])
    if ([string]::IsNullOrWhiteSpace($name) -or $name -eq "1" -or $name -contains "Họ và tên") { continue }
    
    $safeName = $name; $safeDob = $dob
    foreach ($c in [System.IO.Path]::GetInvalidFileNameChars()) { $safeName = $safeName.Replace($c, '_'); $safeDob = $safeDob.Replace($c, '_') }
    $safeName = $safeName.Trim(); $safeDob = $safeDob.Trim()
    
    $baseFilename = "$safeName`_$safeDob"
    $texFile = Join-Path $texFolder "$baseFilename.tex"; $docFile = Join-Path $wordFolder "$baseFilename.doc"
    
    $rawImgLink = ($row.$($headers[20]) -split "`n" -split "`r")[0].Trim()
    $rawTeacherLink = ($row.$($headers[40]) -split "`n" -split "`r")[0].Trim()
    $rawFbLink = ($row.$($headers[25]) -split "`n" -split "`r")[0].Trim()
    
    $imgPath = Join-Path $imgFolder "$baseFilename.jpg"
    $hasImg = Get-Avatar -teacherUrl $rawTeacherLink -gdriveUrl $rawImgLink -outPath $imgPath
    
    # PDF LATEX
    $sbTex = New-Object System.Text.StringBuilder
    $sbTex.AppendLine("\documentclass[11pt, a4paper]{article}") | Out-Null
    $sbTex.AppendLine("\usepackage{fontspec}\setmainfont{Arial}") | Out-Null
    $sbTex.AppendLine("\usepackage[margin=1.5cm]{geometry}") | Out-Null
    $sbTex.AppendLine("\usepackage{hyperref}\usepackage{graphicx}") | Out-Null
    $sbTex.AppendLine("\newcommand{\cvsection}[1]{\vspace{0.8em}\noindent{\Large \textbf{#1}} \\[-0.6em]\noindent\rule{\textwidth}{0.8pt} \\[-0.2em]}") | Out-Null
    $sbTex.AppendLine("\pagestyle{empty}\setlength{\parindent}{0pt}\setlength{\parskip}{0.5em}") | Out-Null
    $sbTex.AppendLine("\begin{document}\noindent") | Out-Null
    if ($hasImg) { $sbTex.AppendLine("\begin{minipage}[t]{0.65\textwidth}") | Out-Null } else { $sbTex.AppendLine("\begin{minipage}[t]{\textwidth}") | Out-Null }
    $sbTex.AppendLine("{\Huge \textbf{$(Escape-Latex $name)}} \\[0.7em]") | Out-Null
    if (Is-ValidField $dob) { $sbTex.AppendLine("\textbf{$(Escape-Latex $txtNgaySinh):} $(Escape-Latex $dob) $\vert$ ") | Out-Null }
    if (Is-ValidField $row.$($headers[5])) { $sbTex.AppendLine("\textbf{$(Escape-Latex $txtDienThoai):} $(Escape-Latex $row.$($headers[5])) \\") | Out-Null } else { $sbTex.AppendLine("\\") | Out-Null }
    if (Is-ValidField $row.$($headers[6])) { $sbTex.AppendLine("\textbf{Email:} $(Escape-Latex $row.$($headers[6])) \\") | Out-Null }
    if (Is-ValidField $row.$($headers[7])) { $sbTex.AppendLine("\textbf{$(Escape-Latex $txtDiaChi):} $(Escape-Latex $row.$($headers[7])) \\") | Out-Null }
    if (Is-ValidField $row.$($headers[4])) { $sbTex.AppendLine("\textbf{$(Escape-Latex $txtMarriage):} $(Escape-Latex $row.$($headers[4]))") | Out-Null }
    $sbTex.AppendLine("\end{minipage}%") | Out-Null
    if ($hasImg) { $imgTexPath = $imgPath.Replace("\", "/"); $sbTex.AppendLine("\hfill\begin{minipage}[t]{0.33\textwidth}\vspace{-0.5cm}\raggedleft\includegraphics[width=6cm,height=6.5cm,keepaspectratio]{$imgTexPath}\end{minipage}") | Out-Null }
    $sbTex.AppendLine("\vspace{0.5em}") | Out-Null

    $subIntro = @()
    if (Is-ValidField $row.$($headers[13])) { $subIntro += "\textbf{$(Escape-Latex $txtHocHam):} $(Escape-Latex $row.$($headers[13]))" }
    if (Is-ValidField $row.$($headers[21])) { $subIntro += "$(Escape-Latex $row.$($headers[21]))" }
    if ($subIntro.Count -gt 0) { $sbTex.AppendLine("\cvsection{$(Escape-Latex $txtGioiThieu)}") | Out-Null; $sbTex.AppendLine($subIntro -join " \\[0.3em]`r`n") | Out-Null }

    $subEdu = @()
    if (Is-ValidField $row.$($headers[27])) { $subEdu += "\textbf{$(Escape-Latex $txtTruongTotNghiep):} $(Escape-Latex $row.$($headers[27]))" }
    if (Is-ValidField $row.$($headers[28])) { $subEdu += "\textbf{$(Escape-Latex $txtChungChi):} $(Escape-Latex $row.$($headers[28]))" }
    if ($subEdu.Count -gt 0) { $sbTex.AppendLine("\cvsection{$(Escape-Latex $txtHocVan)}") | Out-Null; $sbTex.AppendLine($subEdu -join " \\`r`n") | Out-Null }

    $subTeaching = @()
    if (Is-ValidField $row.$($headers[12])) { $s = "\textbf{$(Escape-Latex $txtMonGiangDay):} $(Escape-Latex $row.$($headers[12]))"; if (Is-ValidField $row.$($headers[19])) { $s += " (Khối: $(Escape-Latex $row.$($headers[19])))" }; $subTeaching += $s }
    if (Is-ValidField $row.$($headers[18])) { $subTeaching += "\textbf{Kinh nghiệm giảng dạy:} \\ $(Escape-Latex $row.$($headers[18]))" }
    if (Is-ValidField $row.$($headers[14])) { $subTeaching += "\textbf{$(Escape-Latex $txtQuaTrinh):} \\ $(Escape-Latex $row.$($headers[14]))" }
    if ($subTeaching.Count -gt 0) { $sbTex.AppendLine("\cvsection{$(Escape-Latex $txtKinhNghiem)}") | Out-Null; $sbTex.AppendLine($subTeaching -join " \\[0.3em]`r`n") | Out-Null }

    $subPhil = @()
    if (Is-ValidField $row.$($headers[22])) { $subPhil += "\textbf{$(Escape-Latex $txtMethod):} \\[0.2em] $(Escape-Latex $row.$($headers[22]))" }
    if (Is-ValidField $row.$($headers[23])) { $subPhil += "\textbf{$(Escape-Latex $txtPhilosophy):} \\[0.2em] $(Escape-Latex $row.$($headers[23]))" }
    if (Is-ValidField $row.$($headers[24])) { $subPhil += "\textbf{$(Escape-Latex $txtTarget):} \\[0.2em] $(Escape-Latex $row.$($headers[24]))" }
    if ($subPhil.Count -gt 0) { $sbTex.AppendLine("\cvsection{$(Escape-Latex $txtKyNang)}") | Out-Null; $sbTex.AppendLine($subPhil -join " \\[0.4em]`r`n") | Out-Null }

    $subAchieve = @()
    if (Is-ValidField $row.$($headers[15])) { $subAchieve += "\textbf{$(Escape-Latex $txtNoiBat):} \\ $(Escape-Latex $row.$($headers[15]))" }
    if (Is-ValidField $row.$($headers[16])) { $subAchieve += "\textbf{$(Escape-Latex $txtSach):} \\ $(Escape-Latex $row.$($headers[16]))" }
    if (Is-ValidField $row.$($headers[17])) { $subAchieve += "\textbf{$(Escape-Latex $txtTruyenThong):} \\ $(Escape-Latex $row.$($headers[17]))" }
    if ($subAchieve.Count -gt 0) { $sbTex.AppendLine("\cvsection{$(Escape-Latex $txtThanhTich)}") | Out-Null; $sbTex.AppendLine($subAchieve -join " \\[0.4em]`r`n") | Out-Null }

    $subLinks = @()
    if (Is-ValidField $row.$($headers[26])) { $subLinks += "\textbf{$(Escape-Latex $txtSoThich):} $(Escape-Latex $row.$($headers[26]))" }
    if (Is-ValidField $rawFbLink) { $subLinks += "\textbf{Facebook:} \url{$(Escape-Latex $rawFbLink)}" }
    if (Is-ValidField $rawTeacherLink) { $subLinks += "\textbf{Link trang giáo viên:} \url{$(Escape-Latex $rawTeacherLink)}" }
    if ($subLinks.Count -gt 0) { $sbTex.AppendLine("\cvsection{$(Escape-Latex $txtLienKet)}") | Out-Null; $sbTex.AppendLine($subLinks -join " \\`r`n") | Out-Null }
    $sbTex.AppendLine("\end{document}") | Out-Null
    [System.IO.File]::WriteAllText($texFile, $sbTex.ToString(), $utf8NoBom)
    
    # 2. WORD OUTPUT (UTF-16 LE HTML is the most compatible with Word on Windows)
    $sbDoc = New-Object System.Text.StringBuilder
    $sbDoc.AppendLine("<html xmlns:o='urn:schemas-microsoft-com:office:office' xmlns:w='urn:schemas-microsoft-com:office:word' xmlns='http://www.w3.org/TR/REC-html40'>") | Out-Null
    $sbDoc.AppendLine("<head><meta http-equiv='Content-Type' content='text/html; charset=utf-8'>") | Out-Null
    $sbDoc.AppendLine("<!--[if gte mso 9]><xml><w:WordDocument><w:View>Print</w:View></w:WordDocument></xml><![endif]-->") | Out-Null
    $sbDoc.AppendLine("<style>body{font-family:'Arial';font-size:11pt;padding:2cm;}.name{font-size:24pt;font-weight:bold;}.section{font-size:16pt;font-weight:bold;border-bottom:2px solid black;margin-top:20px;}</style></head><body>") | Out-Null
    $sbDoc.AppendLine("<div class='name'>$(Escape-Html $name)</div>") | Out-Null
    if (Is-ValidField $dob) { $sbDoc.AppendLine("<div>${txtNgaySinh}: $(Escape-Html $dob)</div>") | Out-Null }
    if (Is-ValidField $row.$($headers[5])) { $sbDoc.AppendLine("<div>${txtDienThoai}: $(Escape-Html $row.$($headers[5]))</div>") | Out-Null }
    if (Is-ValidField $row.$($headers[6])) { $sbDoc.AppendLine("<div>Email: $(Escape-Html $row.$($headers[6]))</div>") | Out-Null }
    if (Is-ValidField $row.$($headers[7])) { $sbDoc.AppendLine("<div>${txtDiaChi}: $(Escape-Html $row.$($headers[7]))</div>") | Out-Null }
    if (Is-ValidField $row.$($headers[4])) { $sbDoc.AppendLine("<div>${txtMarriage}: $(Escape-Html $row.$($headers[4]))</div>") | Out-Null }

    if ($subIntro.Count -gt 0) { $sbDoc.AppendLine("<div class='section'>$txtGioiThieu</div>") | Out-Null; if (Is-ValidField $row.$($headers[13])) { $sbDoc.AppendLine("<div><strong>${txtHocHam}:</strong> $(Escape-Html $row.$($headers[13]))</div>") | Out-Null }; if (Is-ValidField $row.$($headers[21])) { $sbDoc.AppendLine("<div>$(Escape-Html $row.$($headers[21]))</div>") | Out-Null } }
    if ($subEdu.Count -gt 0) { $sbDoc.AppendLine("<div class='section'>$txtHocVan</div>") | Out-Null; if (Is-ValidField $row.$($headers[27])) { $sbDoc.AppendLine("<div><strong>${txtTruongTotNghiep}:</strong> $(Escape-Html $row.$($headers[27]))</div>") | Out-Null }; if (Is-ValidField $row.$($headers[28])) { $sbDoc.AppendLine("<div><strong>${txtChungChi}:</strong> $(Escape-Html $row.$($headers[28]))</div>") | Out-Null } }
    if ($subTeaching.Count -gt 0) { $sbDoc.AppendLine("<div class='section'>$txtKinhNghiem</div>") | Out-Null; if (Is-ValidField $row.$($headers[12])) { $sbDoc.AppendLine("<div><strong>${txtMonGiangDay}:</strong> $(Escape-Html $row.$($headers[12])) $(if (Is-ValidField $row.$($headers[19])){"(Khối: "+$row.$($headers[19])+")"})</div>") | Out-Null }; if (Is-ValidField $row.$($headers[18])) { $sbDoc.AppendLine("<div><strong>Kinh nghiệm giảng dạy:</strong><br/>$(Escape-Html $row.$($headers[18]))</div>") | Out-Null }; if (Is-ValidField $row.$($headers[14])) { $sbDoc.AppendLine("<div><strong>${txtQuaTrinh}:</strong><br/>$(Escape-Html $row.$($headers[14]))</div>") | Out-Null } }
    if ($subPhil.Count -gt 0) { $sbDoc.AppendLine("<div class='section'>$txtKyNang</div>") | Out-Null; if (Is-ValidField $row.$($headers[22])) { $sbDoc.AppendLine("<div><strong>${txtMethod}:</strong><br/>$(Escape-Html $row.$($headers[22]))</div>") | Out-Null }; if (Is-ValidField $row.$($headers[23])) { $sbDoc.AppendLine("<div><strong>${txtPhilosophy}:</strong><br/>$(Escape-Html $row.$($headers[23]))</div>") | Out-Null }; if (Is-ValidField $row.$($headers[24])) { $sbDoc.AppendLine("<div><strong>${txtTarget}:</strong><br/>$(Escape-Html $row.$($headers[24]))</div>") | Out-Null } }
    if ($subAchieve.Count -gt 0) { $sbDoc.AppendLine("<div class='section'>$txtThanhTich</div>") | Out-Null; if (Is-ValidField $row.$($headers[15])) { $sbDoc.AppendLine("<div><strong>${txtNoiBat}:</strong><br/>$(Escape-Html $row.$($headers[15]))</div>") | Out-Null }; if (Is-ValidField $row.$($headers[16])) { $sbDoc.AppendLine("<div><strong>${txtSach}:</strong><br/>$(Escape-Html $row.$($headers[16]))</div>") | Out-Null }; if (Is-ValidField $row.$($headers[17])) { $sbDoc.AppendLine("<div><strong>${txtTruyenThong}:</strong><br/>$(Escape-Html $row.$($headers[17]))</div>") | Out-Null } }
    if ($subLinks.Count -gt 0) { $sbDoc.AppendLine("<div class='section'>$txtLienKet</div>") | Out-Null; if (Is-ValidField $row.$($headers[26])) { $sbDoc.AppendLine("<div><strong>${txtSoThich}:</strong> $(Escape-Html $row.$($headers[26]))</div>") | Out-Null }; if (Is-ValidField $rawFbLink) { $sbDoc.AppendLine("<div><strong>Facebook:</strong> $rawFbLink</div>") | Out-Null }; if (Is-ValidField $rawTeacherLink) { $sbDoc.AppendLine("<div><strong>Link trang giáo viên:</strong> $rawTeacherLink</div>") | Out-Null } }
    $sbDoc.AppendLine("</body></html>") | Out-Null
    [System.IO.File]::WriteAllText($docFile, $sbDoc.ToString(), $utf8Bom)
    
    # PDF RUN ASYNC
    $proc = Start-Process -FilePath "xelatex" -ArgumentList "-interaction=nonstopmode", "-output-directory=`"$cvFolder`"", "`"$texFile`"" -Wait:$false -NoNewWindow -PassThru
    $jobs += [PSCustomObject]@{ Process = $proc; Base = $baseFilename; Row = $row; Tex = $texFile }
    if ($jobs.Count -ge $maxConcurrent) {
        $jobs.Process | Wait-Process
        foreach ($j in $jobs) {
            if (Test-Path -Path (Join-Path $cvFolder "$($j.Base).pdf")) { $j.Row | Add-Member -MemberType NoteProperty -Name 'link_pdf' -Value (Join-Path $cvFolder "$($j.Base).pdf") -Force; $j.Row | Add-Member -MemberType NoteProperty -Name 'link_word' -Value (Join-Path $wordFolder "$($j.Base).doc") -Force } else { $j.Row | Add-Member -MemberType NoteProperty -Name 'link_pdf' -Value "Lỗi biên dịch" -Force; $j.Row | Add-Member -MemberType NoteProperty -Name 'link_word' -Value "Lỗi biên dịch" -Force }
            $newData += $j.Row
            foreach ($ext in @(".aux", ".log", ".out")) { $f = Join-Path $cvFolder "$($j.Base)$ext"; if (Test-Path $f) { Remove-Item $f -Force } }
            if (Test-Path $j.Tex) { Remove-Item $j.Tex -Force }
        }
        $jobs = @()
    }
}
if ($jobs.Count -gt 0) {
    $jobs.Process | Wait-Process
    foreach ($j in $jobs) {
        if (Test-Path -Path (Join-Path $cvFolder "$($j.Base).pdf")) { $j.Row | Add-Member -MemberType NoteProperty -Name 'link_pdf' -Value (Join-Path $cvFolder "$($j.Base).pdf") -Force; $j.Row | Add-Member -MemberType NoteProperty -Name 'link_word' -Value (Join-Path $wordFolder "$($j.Base).doc") -Force } else { $j.Row | Add-Member -MemberType NoteProperty -Name 'link_pdf' -Value "Lỗi biên dịch" -Force; $j.Row | Add-Member -MemberType NoteProperty -Name 'link_word' -Value "Lỗi biên dịch" -Force }
        $newData += $j.Row
        foreach ($ext in @(".aux", ".log", ".out")) { $f = Join-Path $cvFolder "$($j.Base)$ext"; if (Test-Path $f) { Remove-Item $f -Force } }
        if (Test-Path $j.Tex) { Remove-Item $j.Tex -Force }
    }
}
$newData | Export-Csv -Path $outputCsv -Encoding UTF8 -NoTypeInformation
Write-Host "Xong!"
