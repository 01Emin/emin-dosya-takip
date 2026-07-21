# Emin Dosya - Eğitim ve Rapor Takip Sistemi

Eğitimlerdeki katılımcı listesini (Excel) ve toplanan belgeleri karşılaştırarak,
kimin belge teslim edip kimin etmediğini otomatik tespit eden masaüstü uygulaması.

## Özellikler
- Birden fazla eğitimi tek panelden yönetme
- Katılımcı listesi (Excel) ile belge klasörünü otomatik karşılaştırma
- Teslim eden / eksik olan katılımcıları arama ve filtreleme
- Sonuçları biçimlendirilmiş Excel raporu olarak dışa aktarma
- Eğitim kayıtlarının kalıcı olarak saklanması (JSON)

## Kurulum
```bash
pip install pandas openpyxl
python egitim_takip_sistemi.py
```

## Kullanım
1. "＋ Yeni Eğitim Aç" butonuna tıkla
2. Eğitim adını gir
3. Katılımcı listesini (içinde "Ad Soyad" sütunu olan .xlsx dosyası) seç
4. Belgelerin toplandığı klasörü seç
5. Uygulama otomatik olarak eksik/teslim edilen belgeleri tespit eder

## Gereksinimler
- Python 3.8+
- pandas
- openpyxl

## Yapılacaklar / Fikirler
- [ ] Eğitim bilgilerini düzenleme (excel/klasör yolunu değiştirme)
- [ ] Toplu eğitim içe/dışa aktarma
- [ ] Windows .exe paketleme (PyInstaller)
