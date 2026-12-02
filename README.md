# E-Defter Mizan Dönüştürücü

GİB e-defter **yevmiye defteri** XML dosyalarını (XBRL-GL) okuyup yıl ve ay bazında
kümülatif **mizan** ve **finansal analiz** içeren bir Excel dosyası üretir.

## Kurulum

```bash
pip install openpyxl
```

## Kullanım

1. Yevmiye defteri XML (veya içinde XML olan .zip) dosyalarını `input_xml/` klasörüne koyun.
2. Çalıştırın:

```bash
python edefter_mizan_donusturucu.py
# ya da
python edefter_mizan_donusturucu.py --giris "D:\edefter\2024" --cikis "D:\raporlar"
```

3. Sonuç `output_excel/` klasörüne yazılır (`Mizan_<VKN>.xlsx`; VKN yoksa `3_Yillik_Aylik_Karsilastirmali_Mizan.xlsx`).

## Okuma

- GİB XBRL-GL yevmiye defteri: `gl-cor:entryHeader` / `entryDetail`, `accountMainID`, `accountSub`,
  `amount` + `debitCreditCode`, `postingDate`.
- Basitleştirilmiş örnek format (`yevmiyeMaddesi` / `yevmiyeSatiri`).
- Kebir defterleri (`entriesType = ledger`) çift sayılmaması için atlanır; berat ve boş dosyalar atlanır.
- Birebir aynı dosyalar (SHA-256) ve aynı yıl içinde tekrar eden yevmiye numaraları atlanır.

## Excel sayfaları

| Sayfa | İçerik |
|---|---|
| `Ozet_Kontrol` | Dönem toplamları (borç = alacak), ters bakiye kontrolü, raporlardan çıkarılan kapanış maddeleri, dosya listesi, şematron benzeri uyarılar |
| `Finansal_Analiz` | Özet bilanço ve gelir tablosu, likidite, finansal yapı, faaliyet, kârlılık oranları, DuPont, Altman Z'', dikey ve yatay analiz (canlı Excel formülleri) |
| `Aylik_Bakiye_Ana` | Ana hesapların ay sonu net bakiyeleri |
| `Yillik_Karsilastirma` | Yıllar arası ana hesap bakiyeleri, fark ve % değişim |
| `YYYYAA` | Her ay için ana hesap / alt hesap kırılımlı kümülatif mizan |
| `Analiz_Veri` | Finansal analizin beslendiği ana hesap bakiyeleri |

## Sınırlamalar

- Her yıl, verideki ilk aydan (açılış fişi dahil) başlayarak kümülatif hesaplanır.
- Yıl sonu kapanış maddeleri (690/692 içeren maddeler ve bilanço kapanış fişi/fişleri) hiçbir rapora alınmaz; tüm sayfalar kapanış öncesi bakiyeleri gösterir. Çıkarılan maddeler `Ozet_Kontrol` sayfasında listelenir.
- Ortalama bakiye yerine dönem sonu bakiyesi, borç devir hızında alışlar yerine SMM kullanılır; yıl içi akım kalemler 12 / (yılın ilk veri ayından geçen ay sayısı) ile yıllıklaştırılır.
- FAVÖK, nakit akış ve piyasa oranları mizandan hesaplanamaz.

`input_xml/ornek_edefter_sentetik.xml` yapay test verisidir.
