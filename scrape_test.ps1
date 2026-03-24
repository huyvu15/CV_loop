$html = (Invoke-WebRequest "https://hocmai.vn/giao-vien/168/co-le-thi-thu-huong.html" -UseBasicParsing).Content
$matches = [regex]::Matches($html, '<img[^>]+src=["'']([^"'']+)["''][^>]*>')
foreach ($m in $matches) {
    $src = $m.Groups[1].Value
    Write-Host $src
}
