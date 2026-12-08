# UYAP Belge Dönüştürücü (`UYAP-Converter`)

**Tam çift yönlü belge dönüştürücü:** UYAP (`.udf`), Microsoft Word (`.docx`), PDF (`.pdf`) ve Markdown (`.md`) formatları arasında **her yönden her yöne** biçim kayıpsız dönüştürme yapan Windows aracı ve sağ tık menüsü eklentisi.

## Desteklenen Dönüşüm Matrisi

| Kaynak \ Hedef | `.udf` | `.docx` | `.pdf` | `.md` | `.html` |
|---|:---:|:---:|:---:|:---:|:---:|
| **UYAP (`.udf`)** | — | ✅ | ✅ | ✅ | ✅ |
| **Word (`.docx`)** | ✅ | — | ✅ | ✅ | ✅ |
| **PDF (`.pdf`)** | ✅ | ✅ | — | ✅ | ✅ |
| **Markdown (`.md`)** | ✅ | ✅ | ✅ | — | ✅ |

## Özellikler

- **UDF ↔ DOCX:** Kalın, italik, altı çizili, üstü çizili, alt/üst simge, font ailesi (`Times New Roman`, `Arial`, `Calibri`, `Georgia` vb. — Türkçe karakterler dahil), punto, renk, vurgu, hizalama, girinti, satır aralığı, listeler, hücre birleştirmeli tablolar, üstbilgi/altbilgi, sayfa sonları ve gömülü görseller birebir korunur.
- **PDF → UDF / DOCX / MD:** PyMuPDF ile font ailesi, punto, kalın, italik, renk, hizalama, girinti, vektör çizimlerden altı/üstü çizili tespiti, tablolar, listeler ve görseller çıkarılır. *(Not: Taranmış resim PDF'leri metin katmanı içermediğinden sayfa görüntüsü olarak aktarılır.)*
- **Markdown → UDF / DOCX / PDF:** Başlıklar (`#`..`######`), kalın/italik/üstü çizili, satır içi HTML (`<u>`, `<sup>`, `<sub>`, `<br>`), listeler, GFM tabloları (sütun hizalamaları dahil), alıntı ve kod blokları birebir biçimli belgeye çevrilir.
- **Tek Tıkla Sağ Tık Menüsü (`.udf`, `.docx`, `.pdf`, `.md`):**
  - Herhangi bir desteklenen dosyaya **Shift + Sağ Tık** (veya *Sağ Tık → Diğer seçenekleri göster*) yapınca **UYAP Dönüştürücü ▸** alt menüsünden tek tıkla hedef formata çevrilir.

## Hızlı Kullanım

1. **Sağ Tık Menüsünü Kur:** `Sag-Tik-Menusu-Kur.bat` dosyasına çift tıklayın (Yönetici izni gerektirmez).
2. **Masaüstü Uygulamasını Aç:** `UYAP-Donusturucu.bat` dosyasına çift tıklayın.
3. **Sağ Tık Menüsünü Kaldır:** `Sag-Tik-Menusu-Kaldir.bat` dosyasına çift tıklayın.

## Komut Satırı Kullanımı

```powershell
.\.venv\Scripts\python.exe -m uyap_converter.cli dilekce.udf --to docx
.\.venv\Scripts\python.exe -m uyap_converter.cli dilekce.md --to udf
.\.venv\Scripts\python.exe -m uyap_converter.cli karar.pdf --to udf
.\.venv\Scripts\python.exe -m uyap_converter.cli taslak.docx --to pdf
```

## Lisans ve Bağımsızlık Feragatnamesi

- **Lisans:** Bu proje [GNU Affero General Public License v3.0 (AGPL-3.0)](LICENSE) ile açık kaynak olarak lisanslanmıştır (`PyMuPDF` bağımlılığı ile tam lisans uyumludur).
- **Feragatname:** `UYAP-Converter`, T.C. Adalet Bakanlığı veya UYAP ile herhangi bir resmî bağı bulunmayan bağımsız bir dosya biçimi dönüştürücüsüdür. "UYAP" ifadesi yalnızca `.udf` dosya formatının teknik uyumluluğunu belirtmek amacıyla kullanılmıştır.


