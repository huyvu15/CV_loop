$inputCsv = "d:\hocmai\hmo_cv\data_cv.csv"
$outputCsv = "d:\hocmai\hmo_cv\data_cv_new.csv"
$cvFolder = "d:\hocmai\hmo_cv\CV_Files"

if (-Not (Test-Path $cvFolder)) {
    New-Item -ItemType Directory -Path $cvFolder | Out-Null
}

$data = Import-Csv -Path $inputCsv -Encoding UTF8

$newData = @()

foreach ($row in $data) {
    # Cột tên và ngày sinh
    $name = $row.'Họ và tên (Theo Chứng minh thư/ Hộ chiếu)'
    $dob = $row.'Ngày sinh'
    
    if ([string]::IsNullOrWhiteSpace($name)) { $name = "Unknown" }
    if ([string]::IsNullOrWhiteSpace($dob)) { $dob = "Unknown" }
    
    # Làm sạch ký tự không được hỗ trợ trong tên file
    $safeName = $name -replace '[\\/*?:"<>|\r\n]', '_'
    $safeDob = $dob -replace '[\\/*?:"<>|\r\n]', '_'
    
    $filename = "$safeName`_$safeDob.txt"
    $filepath = Join-Path -Path $cvFolder -ChildPath $filename
    
    # Ghi file CV
    $content = "HỒ SƠ CV`r`n==============================`r`n"
    foreach ($prop in $row.psobject.properties) {
        $key = $prop.Name
        $val = $prop.Value
        $content += "$key: $val`r`n"
    }
    
    Set-Content -Path $filepath -Value $content -Encoding UTF8
    
    # Thêm cột link
    $row | Add-Member -MemberType NoteProperty -Name 'link' -Value $filepath
    $newData += $row
}

$newData | Export-Csv -Path $outputCsv -Encoding UTF8 -NoTypeInformation
Write-Host "Đã hoàn thành! Các file CV được lưu tại thư mục: $cvFolder"
Write-Host "File dữ liệu mới kèm cột 'link' được lưu tại: $outputCsv"
