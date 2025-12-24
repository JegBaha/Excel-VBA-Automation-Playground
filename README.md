# Excel VBA Automation Toolkit (SAP Export Mock)

Bu proje, Excel VBA ile loglama, hata yönetimi, çok kaynaklı veri alma (SAP CSV, JSON), dashboard yenileme ve çok dilli UserForm örneğini içeren küçük bir otomasyon setidir. Mock SAP CSV ve JSON müşteri datası dahildir.

## Klasörler
- `data/mock_sap_export.csv`: SAP ALV export sahte verisi.
- `data/customers.json`: Müşteri master örneği (JSON).
- `project/vba/*.bas`, `project/vba/frmControl.frm`: VBA modül ve UserForm kaynakları.

## Önerilen çalışma kitabı yapısı
- Sayfalar: `Config`, `Log`, `Raw_SAP`, `Staging`, `Dashboard`, `Customers`.
- `Config` içeriği (örnek):
  - B1: Mock SAP CSV yolu (ör: `C:\path\to\mock_sap_export.csv`)
  - B2: LogRetentionDays (ör: `30`)
  - Dil tablosu (A5:C9):
    - A: Key, B: EN, C: TR  
    - `BTN_LOAD_SAP` → "Load SAP CSV" / "SAP CSV Yükle"  
    - `BTN_REFRESH` → "Refresh Dashboard" / "Dashboard Yenile"  
    - `BTN_IMPORT_JSON` → "Import JSON" / "JSON Yükle"  
    - `LBL_LANG` → "Language" / "Dil"
- `Log` sütunları: A=Timestamp, B=User, C=Action, D=Status, E=Message (A1:E1 başlık).

## Makro modülleri
- `modLog`: LogEvent, PruneLog.
- `modErrors`: HandleError.
- `modIO`: ImportCsvToSheet, ImportJsonToSheet (JScript üzerinden basit JSON parse), CopySheet.
- `modSAP`: LoadSapExport, TransformSapData (türev kolonlar), RefreshDashboard.
- `modMain`: RunAll, ImportCsvInteractive, ImportJsonCustomers.
- `frmControl`: UserForm; EN/TR toggle, SAP CSV seçimi, dashboard yenileme, JSON import.

## Kullanım adımları (Excel içinde)
1. `Config` sayfasında B1’e `data/mock_sap_export.csv` tam yolunu yazın; B2’ye log saklama süresi (gün) girin; dil tablosunu ekleyin.
2. `Log` sayfasına başlıkları (A1:E1) ekleyin; diğer sayfaları oluşturun (`Raw_SAP`, `Staging`, `Dashboard`, `Customers`).
3. VBA editörde `project/vba` altındaki `.bas` ve `frmControl.frm` dosyalarını içeri aktarın.
4. `Dashboard` için pivot veya grafik oluşturun; veri kaynağı `Staging` olsun. Buton ekleyip makrolara bağlayın: RunAll, ImportCsvInteractive, ImportJsonCustomers, RefreshDashboard.
5. `frmControl.Show` ile UserForm’u açıp EN/TR değişimini test edin.

## CV cümleleri
- Developed advanced Excel VBA automation with logging, structured error handling, and multi-source (SAP export, CSV, JSON) data consolidation into KPI dashboards.
- Designed Power Automate approval flows integrating SharePoint, Excel, and Teams notifications for supplier onboarding.

## Notlar
- JSON import basit ScriptControl kullanır; bazı ortamlar için Windows Script Host açık olmalıdır.
- Döviz çevirimi örnek oranla yapılır (USD→EUR 0.9). Gerçek oranlar için tablo ekleyebilirsiniz.
