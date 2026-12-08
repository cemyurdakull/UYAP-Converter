# UYAP Dönüştürücü - Windows Sağ Tık Menüsü Kurulum Betiği
# Yönetici (Admin) izni gerektirmez; yalnızca geçerli kullanıcı (HKCU) için kurar.

$ErrorActionPreference = "Stop"

$ProjectRoot = Split-Path -Parent $PSScriptRoot
$PythonW = Join-Path $ProjectRoot ".venv\Scripts\pythonw.exe"
if (-not (Test-Path $PythonW)) {
    $PythonW = (Get-Command pythonw.exe -ErrorAction SilentlyContinue).Source
}
if (-not $PythonW) {
    throw "pythonw.exe bulunamadı! Lütfen önce Python sanal ortamının kurulu olduğundan emin olun."
}

$RunnerScript = Join-Path $ProjectRoot "scripts\context_runner.pyw"
$IconPath = "C:\Uyap\Uyap Kelime Islemci\uyapicon.ico"
if (-not (Test-Path $IconPath)) {
    $IconPath = "imageres.dll,-102"
}

function Register-CascadeMenu {
    param(
        [string]$Extension,
        [string]$MenuKeyName,
        [string]$MenuTitle,
        [array]$Items
    )

    $basePath = "HKCU:\Software\Classes\SystemFileAssociations\$Extension\shell\$MenuKeyName"
    if (Test-Path $basePath) {
        Remove-Item -Path $basePath -Recurse -Force
    }

    New-Item -Path $basePath -Force | Out-Null
    New-ItemProperty -Path $basePath -Name "MUIVerb" -Value $MenuTitle -PropertyType String -Force | Out-Null
    New-ItemProperty -Path $basePath -Name "SubCommands" -Value "" -PropertyType String -Force | Out-Null
    New-ItemProperty -Path $basePath -Name "Icon" -Value $IconPath -PropertyType String -Force | Out-Null

    $shellSub = Join-Path $basePath "shell"
    New-Item -Path $shellSub -Force | Out-Null

    foreach ($item in $Items) {
        $itemKey = Join-Path $shellSub $item.Key
        $cmdKey = Join-Path $itemKey "command"
        New-Item -Path $cmdKey -Force | Out-Null
        New-ItemProperty -Path $itemKey -Name "MUIVerb" -Value $item.Title -PropertyType String -Force | Out-Null
        if ($item.Icon) {
            New-ItemProperty -Path $itemKey -Name "Icon" -Value $item.Icon -PropertyType String -Force | Out-Null
        }
        $cmdLine = "`"$PythonW`" `"$RunnerScript`" --to $($item.Format) --notify `"%1`""
        Set-Item -Path $cmdKey -Value $cmdLine
    }
}

# 1. .udf dosyalarına sağ tık menüsü
$udfItems = @(
    @{ Key = "01_to_docx"; Title = "Word'e Çevir (.docx)";      Format = "docx"; Icon = "imageres.dll,-102" },
    @{ Key = "02_to_pdf";  Title = "PDF'e Çevir (.pdf)";        Format = "pdf";  Icon = "imageres.dll,-102" },
    @{ Key = "03_to_md";   Title = "Markdown'a Çevir (.md)";    Format = "md";   Icon = "imageres.dll,-102" },
    @{ Key = "04_to_html"; Title = "HTML'e Çevir (.html)";      Format = "html"; Icon = "imageres.dll,-102" }
)
Register-CascadeMenu -Extension ".udf" -MenuKeyName "UyapDonusturucu" -MenuTitle "UYAP Dönüştürücü" -Items $udfItems

# 2. .docx dosyalarına sağ tık menüsü
$docxItems = @(
    @{ Key = "01_to_udf";  Title = "UYAP UDF'ye Çevir (.udf)";  Format = "udf";  Icon = $IconPath },
    @{ Key = "02_to_pdf";  Title = "PDF'e Çevir (.pdf)";        Format = "pdf";  Icon = "imageres.dll,-102" },
    @{ Key = "03_to_md";   Title = "Markdown'a Çevir (.md)";    Format = "md";   Icon = "imageres.dll,-102" },
    @{ Key = "04_to_html"; Title = "HTML'e Çevir (.html)";      Format = "html"; Icon = "imageres.dll,-102" }
)
Register-CascadeMenu -Extension ".docx" -MenuKeyName "UyapDonusturucu" -MenuTitle "UYAP Dönüştürücü" -Items $docxItems

# 3. .pdf dosyalarına sağ tık menüsü
$pdfItems = @(
    @{ Key = "01_to_udf";  Title = "UYAP UDF'ye Çevir (.udf)";  Format = "udf";  Icon = $IconPath },
    @{ Key = "02_to_docx"; Title = "Word'e Çevir (.docx)";      Format = "docx"; Icon = "imageres.dll,-102" },
    @{ Key = "03_to_md";   Title = "Markdown'a Çevir (.md)";    Format = "md";   Icon = "imageres.dll,-102" },
    @{ Key = "04_to_html"; Title = "HTML'e Çevir (.html)";      Format = "html"; Icon = "imageres.dll,-102" }
)
Register-CascadeMenu -Extension ".pdf" -MenuKeyName "UyapDonusturucu" -MenuTitle "UYAP Dönüştürücü" -Items $pdfItems

# 4. .md dosyalarına sağ tık menüsü
$mdItems = @(
    @{ Key = "01_to_udf";  Title = "UYAP UDF'ye Çevir (.udf)";  Format = "udf";  Icon = $IconPath },
    @{ Key = "02_to_docx"; Title = "Word'e Çevir (.docx)";      Format = "docx"; Icon = "imageres.dll,-102" },
    @{ Key = "03_to_pdf";  Title = "PDF'e Çevir (.pdf)";        Format = "pdf";  Icon = "imageres.dll,-102" },
    @{ Key = "04_to_html"; Title = "HTML'e Çevir (.html)";      Format = "html"; Icon = "imageres.dll,-102" }
)
Register-CascadeMenu -Extension ".md" -MenuKeyName "UyapDonusturucu" -MenuTitle "UYAP Dönüştürücü" -Items $mdItems

Write-Output "OK: .udf, .docx, .pdf ve .md sağ tık menüleri kuruldu ($ProjectRoot)."
