# E-Defter Mizan Dönüştürücü

GİB e-defter **yevmiye defteri** XML dosyalarını (XBRL-GL) okuyup yıl ve ay bazında
kümülatif **mizan** ve **finansal analiz** içeren bir Excel dosyası üretir.

## Kurulum (Windows, tek tıkla)

[`kurulum.bat`](kurulum.bat) dosyasını indirip çift tıklayın. Kurulum:

1. Python 3 yoksa kurar (önce `winget`, olmazsa python.org'dan indirir; yönetici izni gerekmez),
2. Programı GitHub'dan indirip `C:\Programlarim\edefter-mizan-donusturucu` klasörüne kopyalar,
3. Programa özel bir Python ortamı (`.venv`) kurup `openpyxl`'i yükler,
4. Masaüstüne **Mizan Dönüştürücü** kısayolunu ekler.

Başka bir klasöre kurmak için: `kurulum.bat "D:\Klasor"`. Kurulumu tekrar çalıştırmak programı günceller;
`input_xml` ve `output_excel` içindeki dosyalarınız silinmez.

Elle kurulum: `pip install -r requirements.txt`

## Kullanım

1. Yevmiye defteri XML (veya içinde XML olan .zip) dosyalarını `input_xml/` klasörüne koyun.
2. Masaüstündeki **Mizan Dönüştürücü** kısayolunu ya da `calistir.bat` dosyasını çalıştırın.
   Bittiğinde çıktı klasörü açılır. Komut satırından da çalıştırılabilir:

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
| `Ozet_Kontrol` | Dönem toplamları (borç = alacak), ters bakiye kontrolü, dosya listesi, şematron benzeri uyarılar |
| `Finansal_Analiz` | Özet bilanço ve gelir tablosu, likidite, finansal yapı, faaliyet, kârlılık oranları, DuPont, Altman Z'', dikey ve yatay analiz (canlı Excel formülleri) |
| `Aylik_Bakiye_Ana` | Ana hesapların ay sonu net bakiyeleri |
| `Yillik_Karsilastirma` | Yıllar arası ana hesap bakiyeleri, fark ve % değişim |
| `YYYYAA` | Her ay için ana hesap / alt hesap kırılımlı kümülatif mizan |
| `Analiz_Veri` | Finansal analizin beslendiği, yıl sonu kapanış fişleri hariç ana hesap bakiyeleri |

## Sınırlamalar

- Finansal analizde yıl sonu kapanış maddeleri (690/692 ve bilanço kapanış fişi) hariç tutulur; yasal mizan sayfaları tüm kayıtları içerir.
- Ortalama bakiye yerine dönem sonu bakiyesi, borç devir hızında alışlar yerine SMM kullanılır; yıl içi akım kalemler 12/ay ile yıllıklaştırılır.
- FAVÖK, nakit akış ve piyasa oranları mizandan hesaplanamaz.

`input_xml/ornek_edefter_sentetik.xml` yapay test verisidir.
