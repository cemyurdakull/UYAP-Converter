# UYAP Dönüştürücü - Windows Sağ Tık Menüsü Kaldırma Betiği

$ErrorActionPreference = "SilentlyContinue"

$targets = @(
    "HKCU:\Software\Classes\SystemFileAssociations\.udf\shell\UyapDonusturucu",
    "HKCU:\Software\Classes\SystemFileAssociations\.docx\shell\UyapDonusturucu",
    "HKCU:\Software\Classes\SystemFileAssociations\.pdf\shell\UyapDonusturucu",
    "HKCU:\Software\Classes\SystemFileAssociations\.md\shell\UyapDonusturucu"
)

foreach ($path in $targets) {
    if (Test-Path $path) {
        Remove-Item -Path $path -Recurse -Force
        Write-Output "Kaldırıldı: $path"
    }
}

Write-Output "OK: Sağ tık menüsü temizlendi."
