#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
E-Defter Yevmiye -> Yıl/Ay Bazlı Mizan Dönüştürücü
====================================================

GİB e-defter yevmiye defteri XML dosyalarını (XBRL-GL formatı) okuyup her
yıl ve ay için kümülatif (yılın ilk veri ayından ay sonuna kadar) mizan üretir.
Yıl sonu kapanış fişleri (690/692 ve bilanço kapanışı) hiçbir rapora alınmaz.

Desteklenen girdiler
  * GİB XBRL-GL yevmiye defteri (edefter:defter > xbrli:xbrl > gl-cor:accountingEntries)
      - gl-cor:entryHeader / gl-cor:entryDetail
      - gl-cor:accountMainID / accountMainDescription / accountSub
      - gl-cor:amount + gl-cor:debitCreditCode (D / C)
      - gl-cor:postingDate (yoksa entryHeader/enteredDate)
  * Basitleştirilmiş örnek format (yevmiyeMaddesi / yevmiyeSatiri / hesapKodu ...)
  * İçinde bu XML'lerin olduğu .zip dosyaları

Atlanan dosyalar
  * Kebir defteri (entriesType = ledger): yevmiye ile aynı kayıtları içerdiği
    için ikinci kez toplanmaması adına atlanır.
  * Berat ve hareket içermeyen dosyalar.
  * İçeriği birebir aynı olan kopyalar (SHA-256 ile tespit edilir).
  * Aynı yıl içinde başka bir dosyada daha önce okunmuş yevmiye madde
    numaraları (aynı VKN için) atlanır ve Kontrol sayfasına yazılır.

Finansal analiz
  Finansal_Analiz sayfası bilanço/gelir tablosu kalemlerini, likidite, finansal yapı,
  faaliyet, kârlılık oranlarını, DuPont, Altman Z'', dikey ve yatay analizi canlı Excel
  formülleriyle hesaplar (kaynak: Analiz_Veri sayfası).

Kullanım
  python edefter_mizan_donusturucu.py
  python edefter_mizan_donusturucu.py --giris "D:\\edefter\\2024" --cikis "D:\\raporlar"

Varsayılan klasörler betiğin yanındaki input_xml ve output_excel klasörleridir.

Gereksinim: pip install openpyxl
"""

import argparse
import hashlib
import io
import os
import re
import sys
import zipfile
from collections import defaultdict, OrderedDict
from datetime import datetime
from decimal import Decimal, InvalidOperation
import xml.etree.ElementTree as ET

try:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
except ImportError:  # pragma: no cover
    print("openpyxl kurulu değil. Kurmak için: pip install openpyxl")
    sys.exit(1)

SIFIR = Decimal("0")
KURUS = Decimal("0.01")
TOLERANS = Decimal("0.005")

BETIK_DIZINI = os.path.dirname(os.path.abspath(__file__))
VARSAYILAN_GIRIS = os.path.join(BETIK_DIZINI, "input_xml")
VARSAYILAN_CIKIS = os.path.join(BETIK_DIZINI, "output_excel")

AY_ADLARI = ["", "Ocak", "Şubat", "Mart", "Nisan", "Mayıs", "Haziran", "Temmuz",
             "Ağustos", "Eylül", "Ekim", "Kasım", "Aralık"]

# ---------------------------------------------------------------------------
# Tekdüzen Hesap Planı ana hesap adları. XBRL-GL dosyalarında ana hesap adı
# (accountMainDescription) zaten bulunur; bu liste yalnızca adın dosyada
# olmadığı durumlarda (ör. basit format) kullanılır.
# ---------------------------------------------------------------------------
THP_ANA_HESAPLAR = {
    "100": "KASA", "101": "ALINAN ÇEKLER", "102": "BANKALAR", "103": "VERİLEN ÇEKLER VE ÖDEME EMİRLERİ (-)",
    "108": "DİĞER HAZIR DEĞERLER", "110": "HİSSE SENETLERİ", "111": "ÖZEL KESİM TAHVİL, SENET VE BONOLARI",
    "112": "KAMU KESİMİ TAHVİL, SENET VE BONOLARI", "118": "DİĞER MENKUL KIYMETLER",
    "119": "MENKUL KIYMETLER DEĞER DÜŞÜKLÜĞÜ KARŞILIĞI (-)", "120": "ALICILAR", "121": "ALACAK SENETLERİ",
    "122": "ALACAK SENETLERİ REESKONTU (-)", "124": "KAZANILMAMIŞ FİNANSAL KİRALAMA FAİZ GELİRLERİ (-)",
    "126": "VERİLEN DEPOZİTO VE TEMİNATLAR", "127": "DİĞER TİCARİ ALACAKLAR",
    "128": "ŞÜPHELİ TİCARİ ALACAKLAR", "129": "ŞÜPHELİ TİCARİ ALACAKLAR KARŞILIĞI (-)",
    "131": "ORTAKLARDAN ALACAKLAR", "132": "İŞTİRAKLERDEN ALACAKLAR", "133": "BAĞLI ORTAKLIKLARDAN ALACAKLAR",
    "135": "PERSONELDEN ALACAKLAR", "136": "DİĞER ÇEŞİTLİ ALACAKLAR", "137": "DİĞER ALACAK SENETLERİ REESKONTU (-)",
    "138": "ŞÜPHELİ DİĞER ALACAKLAR", "139": "ŞÜPHELİ DİĞER ALACAKLAR KARŞILIĞI (-)",
    "150": "İLK MADDE VE MALZEME", "151": "YARI MAMULLER - ÜRETİM", "152": "MAMULLER", "153": "TİCARİ MALLAR",
    "157": "DİĞER STOKLAR", "158": "STOK DEĞER DÜŞÜKLÜĞÜ KARŞILIĞI (-)", "159": "VERİLEN SİPARİŞ AVANSLARI",
    "170": "YILLARA YAYGIN İNŞAAT VE ONARIM MALİYETLERİ", "178": "YILLARA YAYGIN İNŞAAT ENFLASYON DÜZELTME HESABI",
    "179": "TAŞERONLARA VERİLEN AVANSLAR", "180": "GELECEK AYLARA AİT GİDERLER", "181": "GELİR TAHAKKUKLARI",
    "190": "DEVREDEN KDV", "191": "İNDİRİLECEK KDV", "192": "DİĞER KDV", "193": "PEŞİN ÖDENEN VERGİLER VE FONLAR",
    "195": "İŞ AVANSLARI", "196": "PERSONEL AVANSLARI", "197": "SAYIM VE TESELLÜM NOKSANLARI",
    "198": "DİĞER ÇEŞİTLİ DÖNEN VARLIKLAR", "199": "DİĞER DÖNEN VARLIKLAR KARŞILIĞI (-)",
    "220": "ALICILAR", "221": "ALACAK SENETLERİ", "222": "ALACAK SENETLERİ REESKONTU (-)",
    "224": "KAZANILMAMIŞ FİNANSAL KİRALAMA FAİZ GELİRLERİ (-)", "226": "VERİLEN DEPOZİTO VE TEMİNATLAR",
    "229": "ŞÜPHELİ ALACAKLAR KARŞILIĞI (-)", "231": "ORTAKLARDAN ALACAKLAR", "232": "İŞTİRAKLERDEN ALACAKLAR",
    "233": "BAĞLI ORTAKLIKLARDAN ALACAKLAR", "235": "PERSONELDEN ALACAKLAR", "236": "DİĞER ÇEŞİTLİ ALACAKLAR",
    "237": "DİĞER ALACAK SENETLERİ REESKONTU (-)", "239": "ŞÜPHELİ DİĞER ALACAKLAR KARŞILIĞI (-)",
    "240": "BAĞLI MENKUL KIYMETLER", "241": "BAĞLI MENKUL KIYMETLER DEĞER DÜŞÜKLÜĞÜ KARŞILIĞI (-)",
    "242": "İŞTİRAKLER", "243": "İŞTİRAKLERE SERMAYE TAAHHÜTLERİ (-)",
    "244": "İŞTİRAKLER SERMAYE PAYLARI DEĞER DÜŞÜKLÜĞÜ KARŞILIĞI (-)", "245": "BAĞLI ORTAKLIKLAR",
    "246": "BAĞLI ORTAKLIKLARA SERMAYE TAAHHÜTLERİ (-)",
    "247": "BAĞLI ORTAKLIKLAR SERMAYE PAYLARI DEĞER DÜŞÜKLÜĞÜ KARŞILIĞI (-)",
    "248": "DİĞER MALİ DURAN VARLIKLAR", "249": "DİĞER MALİ DURAN VARLIKLAR KARŞILIĞI (-)",
    "250": "ARAZİ VE ARSALAR", "251": "YERALTI VE YERÜSTÜ DÜZENLERİ", "252": "BİNALAR",
    "253": "TESİS, MAKİNE VE CİHAZLAR", "254": "TAŞITLAR", "255": "DEMİRBAŞLAR", "256": "DİĞER MADDİ DURAN VARLIKLAR",
    "257": "BİRİKMİŞ AMORTİSMANLAR (-)", "258": "YAPILMAKTA OLAN YATIRIMLAR", "259": "VERİLEN AVANSLAR",
    "260": "HAKLAR", "261": "ŞEREFİYE", "262": "KURULUŞ VE ÖRGÜTLENME GİDERLERİ", "263": "ARAŞTIRMA VE GELİŞTİRME GİDERLERİ",
    "264": "ÖZEL MALİYETLER", "267": "DİĞER MADDİ OLMAYAN DURAN VARLIKLAR", "268": "BİRİKMİŞ AMORTİSMANLAR (-)",
    "269": "VERİLEN AVANSLAR", "271": "ARAMA GİDERLERİ", "272": "HAZIRLIK VE GELİŞTİRME GİDERLERİ",
    "277": "DİĞER ÖZEL TÜKENMEYE TABİ VARLIKLAR", "278": "BİRİKMİŞ TÜKENME PAYLARI (-)", "279": "VERİLEN AVANSLAR",
    "280": "GELECEK YILLARA AİT GİDERLER", "281": "GELİR TAHAKKUKLARI", "291": "GELECEK YILLARDA İNDİRİLECEK KDV",
    "292": "DİĞER KDV", "293": "GELECEK YILLAR İHTİYACI STOKLAR", "294": "ELDEN ÇIKARILACAK STOKLAR VE MADDİ DURAN VARLIKLAR",
    "295": "PEŞİN ÖDENEN VERGİLER VE FONLAR", "297": "DİĞER ÇEŞİTLİ DURAN VARLIKLAR",
    "298": "STOK DEĞER DÜŞÜKLÜĞÜ KARŞILIĞI (-)", "299": "BİRİKMİŞ AMORTİSMANLAR (-)",
    "300": "BANKA KREDİLERİ", "301": "FİNANSAL KİRALAMA İŞLEMLERİNDEN BORÇLAR",
    "302": "ERTELENMİŞ FİNANSAL KİRALAMA BORÇLANMA MALİYETLERİ (-)", "303": "UZUN VADELİ KREDİLERİN ANAPARA TAKSİTLERİ VE FAİZLERİ",
    "304": "TAHVİL ANAPARA BORÇ, TAKSİT VE FAİZLERİ", "305": "ÇIKARILMIŞ BONOLAR VE SENETLER",
    "306": "ÇIKARILMIŞ DİĞER MENKUL KIYMETLER", "308": "MENKUL KIYMETLER İHRAÇ FARKI (-)", "309": "DİĞER MALİ BORÇLAR",
    "320": "SATICILAR", "321": "BORÇ SENETLERİ", "322": "BORÇ SENETLERİ REESKONTU (-)",
    "326": "ALINAN DEPOZİTO VE TEMİNATLAR", "329": "DİĞER TİCARİ BORÇLAR", "331": "ORTAKLARA BORÇLAR",
    "332": "İŞTİRAKLERE BORÇLAR", "333": "BAĞLI ORTAKLIKLARA BORÇLAR", "335": "PERSONELE BORÇLAR",
    "336": "DİĞER ÇEŞİTLİ BORÇLAR", "337": "DİĞER BORÇ SENETLERİ REESKONTU (-)", "340": "ALINAN SİPARİŞ AVANSLARI",
    "349": "ALINAN DİĞER AVANSLAR", "350": "YILLARA YAYGIN İNŞAAT VE ONARIM HAKEDİŞ BEDELLERİ",
    "358": "YILLARA YAYGIN İNŞAAT ENFLASYON DÜZELTME HESABI", "360": "ÖDENECEK VERGİ VE FONLAR",
    "361": "ÖDENECEK SOSYAL GÜVENLİK KESİNTİLERİ", "368": "VADESİ GEÇMİŞ, ERTELENMİŞ VEYA TAKSİTLENDİRİLMİŞ VERGİ VE DİĞER YÜKÜMLÜLÜKLER",
    "369": "ÖDENECEK DİĞER YÜKÜMLÜLÜKLER", "370": "DÖNEM KÂRI VERGİ VE DİĞER YASAL YÜKÜMLÜLÜK KARŞILIKLARI",
    "371": "DÖNEM KÂRININ PEŞİN ÖDENEN VERGİ VE DİĞER YÜKÜMLÜLÜKLERİ (-)", "372": "KIDEM TAZMİNATI KARŞILIĞI",
    "373": "MALİYET GİDERLERİ KARŞILIĞI", "379": "DİĞER BORÇ VE GİDER KARŞILIKLARI", "380": "GELECEK AYLARA AİT GELİRLER",
    "381": "GİDER TAHAKKUKLARI", "391": "HESAPLANAN KDV", "392": "DİĞER KDV", "393": "MERKEZ VE ŞUBELER CARİ HESABI",
    "397": "SAYIM VE TESELLÜM FAZLALARI", "399": "DİĞER ÇEŞİTLİ YABANCI KAYNAKLAR",
    "400": "BANKA KREDİLERİ", "401": "FİNANSAL KİRALAMA İŞLEMLERİNDEN BORÇLAR",
    "402": "ERTELENMİŞ FİNANSAL KİRALAMA BORÇLANMA MALİYETLERİ (-)", "405": "ÇIKARILMIŞ TAHVİLLER",
    "407": "ÇIKARILMIŞ DİĞER MENKUL KIYMETLER", "408": "MENKUL KIYMETLER İHRAÇ FARKI (-)", "409": "DİĞER MALİ BORÇLAR",
    "420": "SATICILAR", "421": "BORÇ SENETLERİ", "422": "BORÇ SENETLERİ REESKONTU (-)",
    "426": "ALINAN DEPOZİTO VE TEMİNATLAR", "429": "DİĞER TİCARİ BORÇLAR", "431": "ORTAKLARA BORÇLAR",
    "432": "İŞTİRAKLERE BORÇLAR", "433": "BAĞLI ORTAKLIKLARA BORÇLAR", "436": "DİĞER ÇEŞİTLİ BORÇLAR",
    "437": "DİĞER BORÇ SENETLERİ REESKONTU (-)", "438": "KAMUYA OLAN ERTELENMİŞ VEYA TAKSİTLENDİRİLMİŞ BORÇLAR",
    "440": "ALINAN SİPARİŞ AVANSLARI", "449": "ALINAN DİĞER AVANSLAR", "472": "KIDEM TAZMİNATI KARŞILIĞI",
    "479": "DİĞER BORÇ VE GİDER KARŞILIKLARI", "480": "GELECEK YILLARA AİT GELİRLER", "481": "GİDER TAHAKKUKLARI",
    "492": "GELECEK YILLARA ERTELENEN VEYA TERKİN EDİLECEK KDV", "493": "TESİSE KATILMA PAYLARI",
    "499": "DİĞER ÇEŞİTLİ UZUN VADELİ YABANCI KAYNAKLAR",
    "500": "SERMAYE", "501": "ÖDENMEMİŞ SERMAYE (-)", "502": "SERMAYE DÜZELTMESİ OLUMLU FARKLARI",
    "503": "SERMAYE DÜZELTMESİ OLUMSUZ FARKLARI (-)", "520": "HİSSE SENETLERİ İHRAÇ PRİMLERİ",
    "521": "HİSSE SENEDİ İPTAL KÂRLARI", "522": "M.D.V. YENİDEN DEĞERLEME ARTIŞLARI",
    "523": "İŞTİRAKLER YENİDEN DEĞERLEME ARTIŞLARI", "524": "MALİYET BEDELİ ARTIŞ FONU", "529": "DİĞER SERMAYE YEDEKLERİ",
    "540": "YASAL YEDEKLER", "541": "STATÜ YEDEKLERİ", "542": "OLAĞANÜSTÜ YEDEKLER", "548": "DİĞER KÂR YEDEKLERİ",
    "549": "ÖZEL FONLAR", "570": "GEÇMİŞ YILLAR KÂRLARI", "580": "GEÇMİŞ YILLAR ZARARLARI (-)",
    "590": "DÖNEM NET KÂRI", "591": "DÖNEM NET ZARARI (-)",
    "600": "YURTİÇİ SATIŞLAR", "601": "YURTDIŞI SATIŞLAR", "602": "DİĞER GELİRLER", "610": "SATIŞTAN İADELER (-)",
    "611": "SATIŞ İSKONTOLARI (-)", "612": "DİĞER İNDİRİMLER (-)", "620": "SATILAN MAMULLER MALİYETİ (-)",
    "621": "SATILAN TİCARİ MALLAR MALİYETİ (-)", "622": "SATILAN HİZMET MALİYETİ (-)",
    "623": "DİĞER SATIŞLARIN MALİYETİ (-)", "630": "ARAŞTIRMA VE GELİŞTİRME GİDERLERİ (-)",
    "631": "PAZARLAMA, SATIŞ VE DAĞITIM GİDERLERİ (-)", "632": "GENEL YÖNETİM GİDERLERİ (-)",
    "640": "İŞTİRAKLERDEN TEMETTÜ GELİRLERİ", "641": "BAĞLI ORTAKLIKLARDAN TEMETTÜ GELİRLERİ",
    "642": "FAİZ GELİRLERİ", "643": "KOMİSYON GELİRLERİ", "644": "KONUSU KALMAYAN KARŞILIKLAR",
    "645": "MENKUL KIYMET SATIŞ KÂRLARI", "646": "KAMBİYO KÂRLARI", "647": "REESKONT FAİZ GELİRLERİ",
    "648": "ENFLASYON DÜZELTMESİ KÂRLARI", "649": "DİĞER OLAĞAN GELİR VE KÂRLAR",
    "653": "KOMİSYON GİDERLERİ (-)", "654": "KARŞILIK GİDERLERİ (-)", "655": "MENKUL KIYMET SATIŞ ZARARLARI (-)",
    "656": "KAMBİYO ZARARLARI (-)", "657": "REESKONT FAİZ GİDERLERİ (-)", "658": "ENFLASYON DÜZELTMESİ ZARARLARI (-)",
    "659": "DİĞER OLAĞAN GİDER VE ZARARLAR (-)", "660": "KISA VADELİ BORÇLANMA GİDERLERİ (-)",
    "661": "UZUN VADELİ BORÇLANMA GİDERLERİ (-)", "671": "ÖNCEKİ DÖNEM GELİR VE KÂRLARI",
    "679": "DİĞER OLAĞANDIŞI GELİR VE KÂRLAR", "680": "ÇALIŞMAYAN KISIM GİDER VE ZARARLARI (-)",
    "681": "ÖNCEKİ DÖNEM GİDER VE ZARARLARI (-)", "689": "DİĞER OLAĞANDIŞI GİDER VE ZARARLAR (-)",
    "690": "DÖNEM KÂRI VEYA ZARARI", "691": "DÖNEM KÂRI VERGİ VE DİĞER YASAL YÜKÜMLÜLÜK KARŞILIKLARI (-)",
    "692": "DÖNEM NET KÂRI VEYA ZARARI", "697": "YILLARA YAYGIN İNŞAAT ENFLASYON DÜZELTME HESABI",
    "698": "ENFLASYON DÜZELTME HESABI",
    "700": "MALİYET MUHASEBESİ BAĞLANTI HESABI", "701": "MALİYET MUHASEBESİ YANSITMA HESABI",
    "710": "DİREKT İLK MADDE VE MALZEME GİDERLERİ", "711": "DİREKT İLK MADDE VE MALZEME YANSITMA HESABI",
    "712": "DİREKT İLK MADDE VE MALZEME FİYAT FARKI", "713": "DİREKT İLK MADDE VE MALZEME MİKTAR FARKI",
    "720": "DİREKT İŞÇİLİK GİDERLERİ", "721": "DİREKT İŞÇİLİK GİDERLERİ YANSITMA HESABI",
    "722": "DİREKT İŞÇİLİK ÜCRET FARKLARI", "723": "DİREKT İŞÇİLİK SÜRE FARKLARI",
    "730": "GENEL ÜRETİM GİDERLERİ", "731": "GENEL ÜRETİM GİDERLERİ YANSITMA HESABI",
    "732": "GENEL ÜRETİM GİDERLERİ BÜTÇE FARKLARI", "733": "GENEL ÜRETİM GİDERLERİ VERİMLİLİK FARKLARI",
    "734": "GENEL ÜRETİM GİDERLERİ KAPASİTE FARKLARI", "740": "HİZMET ÜRETİM MALİYETİ",
    "741": "HİZMET ÜRETİM MALİYETİ YANSITMA HESABI", "742": "HİZMET ÜRETİM MALİYETİ FARK HESAPLARI",
    "750": "ARAŞTIRMA VE GELİŞTİRME GİDERLERİ", "751": "ARAŞTIRMA VE GELİŞTİRME GİDERLERİ YANSITMA HESABI",
    "752": "ARAŞTIRMA VE GELİŞTİRME GİDER FARKLARI", "760": "PAZARLAMA, SATIŞ VE DAĞITIM GİDERLERİ",
    "761": "PAZARLAMA, SATIŞ VE DAĞITIM GİDERLERİ YANSITMA HESABI", "762": "PAZARLAMA, SATIŞ VE DAĞITIM GİDERLERİ FARK HESABI",
    "770": "GENEL YÖNETİM GİDERLERİ", "771": "GENEL YÖNETİM GİDERLERİ YANSITMA HESABI",
    "772": "GENEL YÖNETİM GİDER FARKLARI HESABI", "780": "FİNANSMAN GİDERLERİ",
    "781": "FİNANSMAN GİDERLERİ YANSITMA HESABI", "782": "FİNANSMAN GİDERLERİ FARK HESABI",
    "790": "GİDER ÇEŞİTLERİ", "791": "GİDER ÇEŞİTLERİ YANSITMA HESABI",
    "900": "BORÇLU NAZIM HESAPLAR", "901": "ALACAKLI NAZIM HESAPLAR",
}


def normal_taraf(ana_kod):
    """Tekdüzen hesap planına göre hesabın olağan bakiye yönü: 'B', 'A' ya da None (kontrol edilmez)."""
    if not re.fullmatch(r"\d{3}", ana_kod or ""):
        return None
    sinif, grup = ana_kod[0], ana_kod[:2]
    ters = "(-)" in THP_ANA_HESAPLAR.get(ana_kod, "")
    if sinif in "12":
        taraf = "B"
    elif sinif in "345":
        taraf = "A"
    elif sinif == "6":
        if grup == "69":
            return None
        return "A" if grup in ("60", "64", "67") else "B"
    else:
        return None
    if ana_kod == "102":
        taraf = "B"
    return ("A" if taraf == "B" else "B") if ters else taraf


def yerel_ad(tag):
    """'{namespace}ad' -> 'ad'"""
    return tag.rsplit("}", 1)[-1] if isinstance(tag, str) else ""


def cocuklar(elem):
    """Elemanın doğrudan çocuklarını yerel ada göre gruplar."""
    d = defaultdict(list)
    for c in elem:
        d[yerel_ad(c.tag)].append(c)
    return d


def metin(elem):
    return (elem.text or "").strip() if elem is not None else ""


def ilk_metin(gruplar, ad):
    lst = gruplar.get(ad)
    return metin(lst[0]) if lst else ""


def tutar_oku(s):
    s = (s or "").strip()
    if not s:
        return SIFIR
    # "1.234,56" gibi Türkçe yazımları da tolere et
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        return Decimal(s)
    except InvalidOperation:
        raise ValueError(f"Geçersiz tutar: '{s}'")


def tarih_oku(s):
    s = (s or "").strip()
    if len(s) < 10:
        return None
    try:
        return datetime.strptime(s[:10], "%Y-%m-%d").date()
    except ValueError:
        return None


def ana_kod_bul(kod):
    rakamlar = re.match(r"\d+", kod or "")
    return rakamlar.group(0)[:3] if rakamlar else (kod or "")


def kirilim_seviyeleri(ana, alt):
    """Hesap kodunun seviyelerini döndürür: 100 -> 100.01 -> 100.01.001"""
    seviyeler = [ana]
    if alt and alt != ana:
        for m in re.finditer(r"[.\-\s/]", alt):
            onek = alt[:m.start()]
            if len(onek) > len(ana) and onek not in seviyeler:
                seviyeler.append(onek)
        if alt not in seviyeler:
            seviyeler.append(alt)
    return seviyeler


# ---------------------------------------------------------------------------
# Okuma
# ---------------------------------------------------------------------------
class Okuyucu:
    def __init__(self):
        self.satirlar = []          # hesap hareketleri
        self.dosya_raporu = []      # dosya bazlı durum
        self.uyarilar = []          # (tür, dosya, yevmiye no, tarih, açıklama)
        self.gorulen_hashler = {}   # sha256 -> ilk dosya adı
        self.gorulen_maddeler = {}  # (vkn, yıl, yevmiye no) -> dosya adı
        self.madde_nolari = defaultdict(list)  # (vkn, yıl) -> [no]

    def uyar(self, tur, dosya, no="", tarih="", aciklama=""):
        self.uyarilar.append((tur, dosya, no, str(tarih or ""), aciklama))

    # -- girişleri topla ----------------------------------------------------
    def kaynaklari_bul(self, giris):
        kaynaklar = []
        for kok, _, dosyalar in os.walk(giris):
            for ad in sorted(dosyalar):
                yol = os.path.join(kok, ad)
                goreli = os.path.relpath(yol, giris)
                if ad.lower().endswith(".xml"):
                    kaynaklar.append((goreli, lambda y=yol: open(y, "rb")))
                elif ad.lower().endswith(".zip"):
                    try:
                        zf = zipfile.ZipFile(yol)
                    except zipfile.BadZipFile:
                        self.dosya_raporu.append([goreli, "HATA", "", "", "", 0, 0, "Bozuk zip dosyası"])
                        continue
                    for uye in sorted(zf.namelist()):
                        if uye.lower().endswith(".xml"):
                            kaynaklar.append((f"{goreli}::{uye}", lambda z=zf, u=uye: z.open(u)))
        return kaynaklar

    def oku(self, giris):
        for ad, ac in self.kaynaklari_bul(giris):
            h = hashlib.sha256()
            with ac() as f:
                for parca in iter(lambda: f.read(1 << 20), b""):
                    h.update(parca)
            ozet = h.hexdigest()
            if ozet in self.gorulen_hashler:
                self.dosya_raporu.append([ad, "ATLANDI", "", "", "", 0, 0,
                                          f"'{self.gorulen_hashler[ozet]}' ile birebir aynı içerik"])
                print(f"  Atlandı (kopya): {ad}")
                continue
            self.gorulen_hashler[ozet] = ad
            print(f"  İşleniyor: {ad}")
            try:
                with ac() as f:
                    self._dosya_oku(ad, f)
            except ET.ParseError as e:
                self.dosya_raporu.append([ad, "HATA", "", "", "", 0, 0, f"XML okunamadı: {e}"])
                print(f"    HATA: {e}")
            except Exception as e:  # beklenmeyen hatayı da raporla ama devam et
                self.dosya_raporu.append([ad, "HATA", "", "", "", 0, 0, f"{type(e).__name__}: {e}"])
                print(f"    HATA: {type(e).__name__}: {e}")

    # -- tek dosya ------------------------------------------------------------
    def _dosya_oku(self, ad, f):
        durum = {"format": "", "vkn": "", "tur": "", "donem_bas": None, "donem_son": None,
                 "madde": 0, "satir": 0, "atlanan_madde": 0, "kebir": False}

        for olay, elem in ET.iterparse(f, events=("end",)):
            ln = yerel_ad(elem.tag)
            if ln == "documentInfo":
                g = cocuklar(elem)
                durum["tur"] = ilk_metin(g, "entriesType").lower()
                durum["donem_bas"] = tarih_oku(ilk_metin(g, "periodCoveredStart"))
                durum["donem_son"] = tarih_oku(ilk_metin(g, "periodCoveredEnd"))
                if durum["tur"] == "ledger":
                    durum["kebir"] = True
                    break
            elif ln == "entityInformation":
                for e in elem.iter():
                    if yerel_ad(e.tag) == "identifierCode" and metin(e):
                        durum["vkn"] = metin(e)
                        break
            elif ln == "entryHeader":
                durum["format"] = "XBRL-GL"
                self._xbrl_madde(ad, elem, durum)
                elem.clear()
            elif ln == "yevmiyeMaddesi":
                durum["format"] = "Basit"
                self._basit_madde(ad, elem, durum)
                elem.clear()

        donem = ""
        if durum["donem_bas"] or durum["donem_son"]:
            donem = f"{durum['donem_bas'] or ''} / {durum['donem_son'] or ''}"
        if durum["kebir"]:
            self.dosya_raporu.append([ad, "ATLANDI", "XBRL-GL", durum["vkn"], donem, 0, 0,
                                      "Kebir defteri (yevmiye ile aynı kayıtlar, çift sayılmaması için atlandı)"])
            print("    Kebir defteri, atlandı.")
            return
        if durum["madde"] == 0 and durum["atlanan_madde"] == 0:
            self.dosya_raporu.append([ad, "ATLANDI", durum["format"], durum["vkn"], donem, 0, 0,
                                      "Yevmiye kaydı bulunamadı (berat veya farklı belge olabilir)"])
            print("    Yevmiye kaydı yok, atlandı.")
            return
        aciklama = "Yevmiye defteri" if durum["tur"] in ("", "journal") else f"entriesType = {durum['tur']}"
        if durum["atlanan_madde"]:
            aciklama += f"; {durum['atlanan_madde']} madde başka dosyada zaten okunduğu için atlandı"
        self.dosya_raporu.append([ad, "İŞLENDİ", durum["format"], durum["vkn"], donem,
                                  durum["madde"], durum["satir"], aciklama])

    def _madde_kaydet(self, ad, durum, no, tarih_madde, satirlar, top_borc=None, top_alacak=None):
        """Bir yevmiye maddesini kontrol edip hareket listesine ekler."""
        vkn = durum["vkn"]
        ilk_tarih = next((s["tarih"] for s in satirlar if s["tarih"]), tarih_madde)
        yil = ilk_tarih.year if ilk_tarih else None

        if no and yil:
            anahtar = (vkn, yil, no)
            onceki = self.gorulen_maddeler.get(anahtar)
            if onceki and onceki != ad:
                self.uyar("Mükerrer madde (atlandı)", ad, no, ilk_tarih,
                          f"Bu yevmiye no {yil} yılı için '{onceki}' dosyasında zaten okundu")
                durum["atlanan_madde"] += 1
                return
            if onceki == ad:
                self.uyar("Mükerrer madde no", ad, no, ilk_tarih, "Aynı dosyada aynı yevmiye no birden fazla kez geçiyor")
            self.gorulen_maddeler[anahtar] = ad
            try:
                self.madde_nolari[(vkn, yil)].append(int(no))
            except ValueError:
                pass

        toplam_b = sum((s["borc"] for s in satirlar), SIFIR)
        toplam_a = sum((s["alacak"] for s in satirlar), SIFIR)
        if abs(toplam_b - toplam_a) > TOLERANS:
            self.uyar("Borç ≠ Alacak", ad, no, ilk_tarih,
                      f"Borç {toplam_b:,.2f} / Alacak {toplam_a:,.2f} / Fark {toplam_b - toplam_a:,.2f}")
        if top_borc is not None and abs(top_borc - toplam_b) > TOLERANS:
            self.uyar("totalDebit uyumsuz", ad, no, ilk_tarih,
                      f"Başlıktaki toplam borç {top_borc:,.2f}, satırların toplamı {toplam_b:,.2f}")
        if top_alacak is not None and abs(top_alacak - toplam_a) > TOLERANS:
            self.uyar("totalCredit uyumsuz", ad, no, ilk_tarih,
                      f"Başlıktaki toplam alacak {top_alacak:,.2f}, satırların toplamı {toplam_a:,.2f}")

        donem_disi_uyarildi = False
        for s in satirlar:
            if not s["tarih"]:
                self.uyar("Tarih yok (atlandı)", ad, no, "", f"Hesap {s['alt_kod'] or s['ana_kod']}")
                continue
            if (not donem_disi_uyarildi and durum["donem_bas"] and durum["donem_son"]
                    and not (durum["donem_bas"] <= s["tarih"] <= durum["donem_son"])):
                donem_disi_uyarildi = True
                self.uyar("Dönem dışı tarih", ad, no, s["tarih"],
                          f"Dosya dönemi {durum['donem_bas']} - {durum['donem_son']}")
            if not re.fullmatch(r"\d{3}", s["ana_kod"] or ""):
                self.uyar("Ana hesap kodu 3 hane değil", ad, no, s["tarih"], f"'{s['ana_kod']}'")
            s.update(vkn=vkn, yil=s["tarih"].year, ay=s["tarih"].month, yevmiye_no=no, dosya=ad)
            self.satirlar.append(s)
            durum["satir"] += 1
        durum["madde"] += 1

    def _xbrl_madde(self, ad, header, durum):
        g = cocuklar(header)
        no = ilk_metin(g, "entryNumberCounter") or ilk_metin(g, "entryNumber")
        tarih_madde = tarih_oku(ilk_metin(g, "enteredDate"))
        top_b = ilk_metin(g, "totalDebit")
        top_a = ilk_metin(g, "totalCredit")
        satirlar = []
        for det in g.get("entryDetail", []):
            dg = cocuklar(det)
            ana_kod = ana_ad = alt_kod = alt_ad = ""
            for hesap in dg.get("account", []):
                hg = cocuklar(hesap)
                ana_kod = ilk_metin(hg, "accountMainID")
                ana_ad = ilk_metin(hg, "accountMainDescription")
                for sub in hg.get("accountSub", []):
                    sg = cocuklar(sub)
                    alt_kod = alt_kod or ilk_metin(sg, "accountSubID")
                    alt_ad = alt_ad or ilk_metin(sg, "accountSubDescription")
            tutar = tutar_oku(ilk_metin(dg, "amount"))
            dc = ilk_metin(dg, "debitCreditCode").upper()
            if dc in ("D", "DEBIT", "B", "BORÇ", "BORC"):
                borc, alacak = tutar, SIFIR
            elif dc in ("C", "CREDIT", "A", "ALACAK"):
                borc, alacak = SIFIR, tutar
            else:
                self.uyar("Geçersiz borç/alacak kodu", ad, no, tarih_madde, f"debitCreditCode = '{dc}', satır atlandı")
                continue
            if tutar < 0:
                self.uyar("Negatif tutar", ad, no, tarih_madde, f"Hesap {alt_kod or ana_kod}: {tutar}")
            tarih = tarih_oku(ilk_metin(dg, "postingDate")) or tarih_madde
            ana_kod = ana_kod or ana_kod_bul(alt_kod)
            if alt_kod and ana_kod and alt_kod != ana_kod and not alt_kod.startswith(ana_kod):
                alt_kod = f"{ana_kod}.{alt_kod}"  # farklı ana hesapların alt kodları çakışmasın
            satirlar.append(dict(tarih=tarih, ana_kod=ana_kod, ana_ad=ana_ad,
                                 alt_kod=alt_kod if alt_kod != ana_kod else "", alt_ad=alt_ad,
                                 borc=borc, alacak=alacak))
        self._madde_kaydet(ad, durum, no, tarih_madde, satirlar,
                           tutar_oku(top_b) if top_b else None, tutar_oku(top_a) if top_a else None)

    def _basit_madde(self, ad, madde, durum):
        g = cocuklar(madde)
        no = ilk_metin(g, "yevmiyeNo")
        tarih = tarih_oku(ilk_metin(g, "islemTarihi"))
        satirlar = []
        for s in g.get("yevmiyeSatiri", []):
            sg = cocuklar(s)
            kod = ilk_metin(sg, "hesapKodu")
            ana = ana_kod_bul(kod)
            satirlar.append(dict(tarih=tarih, ana_kod=ana, ana_ad="",
                                 alt_kod=kod if kod != ana else "", alt_ad=ilk_metin(sg, "hesapAdi"),
                                 borc=tutar_oku(ilk_metin(sg, "borcTutari")),
                                 alacak=tutar_oku(ilk_metin(sg, "alacakTutari"))))
        self._madde_kaydet(ad, durum, no, tarih, satirlar)

    def sira_kontrolu(self):
        """Yevmiye madde numaralarının yıl içinde kesintisiz olup olmadığına bakar."""
        for (vkn, yil), nolar in sorted(self.madde_nolari.items()):
            kume = sorted(set(nolar))
            if not kume:
                continue
            eksik = [n for n in range(kume[0], kume[-1] + 1) if n not in set(kume)]
            if kume[0] != 1:
                self.uyar("Yevmiye no 1'den başlamıyor", "", kume[0], "",
                          f"{yil} yılı ilk yevmiye no {kume[0]} (önceki aylar eksik olabilir)")
            if eksik:
                self.uyar("Yevmiye no boşluğu", "", "", "",
                          f"{yil}: eksik numaralar {aralik_yaz(eksik)}")


def aralik_yaz(sayilar, limit=30):
    parcalar, bas, onceki = [], None, None
    for n in sayilar:
        if bas is None:
            bas = onceki = n
        elif n == onceki + 1:
            onceki = n
        else:
            parcalar.append(f"{bas}-{onceki}" if bas != onceki else str(bas))
            bas = onceki = n
    if bas is not None:
        parcalar.append(f"{bas}-{onceki}" if bas != onceki else str(bas))
    return ", ".join(parcalar[:limit]) + (" ..." if len(parcalar) > limit else "")


# ---------------------------------------------------------------------------
# Mizan hesaplama
# ---------------------------------------------------------------------------
def mizan_hesapla(satirlar, sabit_donemler=None):
    """
    Dönüş: dict
      donemler: [(yil, ay), ...]
      hesaplar: OrderedDict kod -> {seviye, ad, ana}
      ay_hareket[(yil, ay)][kod] = [borç, alacak]
      kumulatif[(yil, ay)][kod] = [borç, alacak]
    """
    adlar = {}
    ana_adlar = {}
    yaprak_seviyeler = {}
    hareket = defaultdict(lambda: defaultdict(lambda: [SIFIR, SIFIR]))

    for s in satirlar:
        ana = s["ana_kod"]
        if s["ana_ad"]:
            ana_adlar.setdefault(ana, s["ana_ad"])
        yaprak = s["alt_kod"] or ana
        if s["alt_kod"] and s["alt_ad"]:
            adlar.setdefault(s["alt_kod"], s["alt_ad"])
        seviyeler = yaprak_seviyeler.setdefault(yaprak, kirilim_seviyeleri(ana, s["alt_kod"]))
        for kod in seviyeler:
            h = hareket[(s["yil"], s["ay"])][kod]
            h[0] += s["borc"]
            h[1] += s["alacak"]

    # Hesap listesi ve seviyeleri
    hesaplar = {}
    for yaprak, seviyeler in yaprak_seviyeler.items():
        ana = seviyeler[0]
        for i, kod in enumerate(seviyeler):
            if kod not in hesaplar:
                ad = ana_adlar.get(kod) or THP_ANA_HESAPLAR.get(kod, "") if i == 0 else adlar.get(kod, "")
                hesaplar[kod] = {"seviye": i, "ad": ad, "ana": ana}

    def sirala(kod):
        return (hesaplar[kod]["ana"], [(0, int(p), "") if p.isdigit() else (1, 0, p) for p in re.split(r"[.\-\s/]", kod)])

    sirali = OrderedDict((k, hesaplar[k]) for k in sorted(hesaplar, key=sirala))

    # Dönemler: her yıl için Ocak'tan (ya da ilk hareketli aydan) son hareketli aya kadar boşluksuz
    yillar = defaultdict(set)
    for (y, a) in hareket:
        yillar[y].add(a)
    donemler = []
    for y in sorted(yillar):
        for a in range(min(yillar[y]), max(yillar[y]) + 1):
            donemler.append((y, a))
    if sabit_donemler is not None:  # analiz verisi yasal mizanla aynı dönemleri kullansın
        donemler = list(sabit_donemler)
        yillar = defaultdict(set)
        for (y, a) in donemler:
            yillar[y].add(a)

    kumulatif = {}
    for y in sorted(yillar):
        toplam = defaultdict(lambda: [SIFIR, SIFIR])
        for a in range(1, max(yillar[y]) + 1):
            for kod, (b, al) in hareket.get((y, a), {}).items():
                toplam[kod][0] += b
                toplam[kod][1] += al
            if (y, a) in donemler:
                kumulatif[(y, a)] = {k: list(v) for k, v in toplam.items()}

    return {"donemler": donemler, "hesaplar": sirali, "ay_hareket": hareket, "kumulatif": kumulatif}


# ---------------------------------------------------------------------------
# Excel
# ---------------------------------------------------------------------------
SAYI = '#,##0.00;[Red]-#,##0.00;"-"'
BASLIK_FONT = Font(bold=True, color="FFFFFF")
BASLIK_DOLGU = PatternFill("solid", fgColor="1F4E78")
ANA_DOLGU = PatternFill("solid", fgColor="DDEBF7")
TOPLAM_DOLGU = PatternFill("solid", fgColor="FFF2CC")
HATA_DOLGU = PatternFill("solid", fgColor="F8CBAD")
KALIN = Font(bold=True)


def baslik_yaz(ws, basliklar, satir=1):
    for i, b in enumerate(basliklar, 1):
        c = ws.cell(row=satir, column=i, value=b)
        c.font = BASLIK_FONT
        c.fill = BASLIK_DOLGU
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def genislik_ayarla(ws, genislikler):
    for i, g in enumerate(genislikler, 1):
        ws.column_dimensions[get_column_letter(i)].width = g


def yuvarla(d):
    return d.quantize(KURUS)


def bakiye(b, a):
    net = b - a
    return (net, SIFIR) if net > 0 else (SIFIR, -net)


def excel_yaz(sonuc, okuyucu, satirlar, cikis_yolu, vkn, analiz_sonuc=None, kapanis_notlari=()):
    wb = Workbook()
    ozet = wb.active
    ozet.title = "Ozet_Kontrol"

    donemler = sonuc["donemler"]
    hesaplar = sonuc["hesaplar"]
    ana_kodlar = [k for k, v in hesaplar.items() if v["seviye"] == 0]

    # --- Dönem bazlı mizan sayfaları -------------------------------------------
    ilk_ay = {}
    for (y, a) in donemler:
        ilk_ay.setdefault(y, a)
    donem_toplamlari = []
    for (y, a) in donemler:
        ws = wb.create_sheet(f"{y}{a:02d}")
        ws["A1"] = f"MİZAN  {y} / {AY_ADLARI[a]}  ({ilk_ay[y]:02d}.{y} - {a:02d}.{y} sonu kümülatif, kapanış fişleri hariç)" + (f"   VKN: {vkn}" if vkn else "")
        ws["A1"].font = Font(bold=True, size=12)
        baslik_yaz(ws, ["Seviye", "Hesap Kodu", "Hesap Adı", "Ay Borç", "Ay Alacak",
                        "Kümülatif Borç", "Kümülatif Alacak", "Borç Bakiye", "Alacak Bakiye"], satir=3)
        ay = sonuc["ay_hareket"].get((y, a), {})
        kum = sonuc["kumulatif"][(y, a)]
        r = 4
        top = [SIFIR] * 6
        for kod, bilgi in hesaplar.items():
            kb, ka = kum.get(kod, [SIFIR, SIFIR])
            if kb == 0 and ka == 0:
                continue  # yıl içinde henüz hareket görmemiş hesap
            ab, aa = ay.get(kod, [SIFIR, SIFIR])
            bb, ba = bakiye(kb, ka)
            degerler = [bilgi["seviye"] + 1, kod, ("    " * bilgi["seviye"]) + bilgi["ad"],
                        yuvarla(ab), yuvarla(aa), yuvarla(kb), yuvarla(ka), yuvarla(bb), yuvarla(ba)]
            for c, v in enumerate(degerler, 1):
                hucre = ws.cell(row=r, column=c, value=v)
                if c >= 4:
                    hucre.number_format = SAYI
                if bilgi["seviye"] == 0:
                    hucre.font = KALIN
                    hucre.fill = ANA_DOLGU
            if bilgi["seviye"] == 0:
                for i, v in enumerate([ab, aa, kb, ka, bb, ba]):
                    top[i] += v
            r += 1
        ws.cell(row=r, column=3, value="GENEL TOPLAM (ana hesaplar)").font = KALIN
        for i, v in enumerate(top):
            c = ws.cell(row=r, column=4 + i, value=yuvarla(v))
            c.number_format = SAYI
            c.font = KALIN
            c.fill = TOPLAM_DOLGU
        ws.cell(row=r, column=3).fill = TOPLAM_DOLGU
        ws.freeze_panes = "D4"
        ws.auto_filter.ref = f"A3:I{r - 1}"
        genislik_ayarla(ws, [7, 16, 42, 16, 16, 18, 18, 16, 16])
        donem_toplamlari.append((y, a, *top))

    # --- Aylık bakiye matrisi (ana hesap) --------------------------------------
    ws = wb.create_sheet("Aylik_Bakiye_Ana", 1)
    ws["A1"] = "Ana hesapların ay sonu net bakiyeleri (Borç bakiye +, Alacak bakiye -), yılın ilk ayından kümülatif, kapanış fişleri hariç"
    ws["A1"].font = KALIN
    baslik_yaz(ws, ["Hesap Kodu", "Hesap Adı"] + [f"{y}-{a:02d}" for y, a in donemler], satir=3)
    for r, kod in enumerate(ana_kodlar, 4):
        ws.cell(row=r, column=1, value=kod).font = KALIN
        ws.cell(row=r, column=2, value=hesaplar[kod]["ad"])
        for c, d in enumerate(donemler, 3):
            kb, ka = sonuc["kumulatif"][d].get(kod, [SIFIR, SIFIR])
            ws.cell(row=r, column=c, value=yuvarla(kb - ka)).number_format = SAYI
    ws.freeze_panes = "C4"
    genislik_ayarla(ws, [12, 40] + [15] * len(donemler))

    # --- Yıllık karşılaştırma ----------------------------------------------------
    yillar = sorted({y for y, _ in donemler})
    son_ay = {y: max(a for yy, a in donemler if yy == y) for y in yillar}
    ws = wb.create_sheet("Yillik_Karsilastirma", 2)
    ws["A1"] = ("Ana hesapların yıl içindeki son ay itibarıyla kapanış öncesi net bakiyeleri (Borç +, Alacak -). "
                "Dönem: " + ", ".join(f"{y} ({AY_ADLARI[son_ay[y]]} sonu)" for y in yillar))
    ws["A1"].font = KALIN
    basliklar = ["Hesap Kodu", "Hesap Adı"] + [str(y) for y in yillar]
    for i in range(1, len(yillar)):
        basliklar += [f"Fark {yillar[i]}-{yillar[i - 1]}", f"Değişim % {yillar[i]}/{yillar[i - 1]}"]
    baslik_yaz(ws, basliklar, satir=3)
    for r, kod in enumerate(ana_kodlar, 4):
        ws.cell(row=r, column=1, value=kod).font = KALIN
        ws.cell(row=r, column=2, value=hesaplar[kod]["ad"])
        netler = []
        for c, y in enumerate(yillar, 3):
            kb, ka = sonuc["kumulatif"][(y, son_ay[y])].get(kod, [SIFIR, SIFIR])
            netler.append(kb - ka)
            ws.cell(row=r, column=c, value=yuvarla(kb - ka)).number_format = SAYI
        c = 3 + len(yillar)
        for i in range(1, len(yillar)):
            ws.cell(row=r, column=c, value=yuvarla(netler[i] - netler[i - 1])).number_format = SAYI
            if netler[i - 1] != 0:
                pc = ws.cell(row=r, column=c + 1, value=float((netler[i] - netler[i - 1]) / abs(netler[i - 1])))
                pc.number_format = "0.0%"
            c += 2
    ws.freeze_panes = "C4"
    genislik_ayarla(ws, [12, 40] + [16] * (len(basliklar) - 2))

    # --- Özet ve kontroller --------------------------------------------------------
    ws = ozet
    ws["A1"] = "E-Defter Mizan Dönüştürme Özeti"
    ws["A1"].font = Font(bold=True, size=13)
    ws["A2"] = f"Oluşturma: {datetime.now():%d.%m.%Y %H:%M}" + (f"   VKN/TCKN: {vkn}" if vkn else "")
    toplam_madde = len({(s['dosya'], s['yevmiye_no']) for s in satirlar})
    ws["A3"] = f"Okunan yevmiye maddesi: {toplam_madde}   Hareket satırı: {len(satirlar)}   Uyarı sayısı: {len(okuyucu.uyarilar)}"

    r = 5
    ws.cell(row=r, column=1, value="Dönem toplamları (borç = alacak kontrolü)").font = KALIN
    r += 1
    baslik_yaz(ws, ["Dönem", "Ay Borç", "Ay Alacak", "Kümülatif Borç", "Kümülatif Alacak",
                    "Borç Bakiye", "Alacak Bakiye", "Durum"], satir=r)
    for y, a, ab, aa, kb, ka, bb, ba in donem_toplamlari:
        r += 1
        tamam = abs(ab - aa) <= TOLERANS and abs(kb - ka) <= TOLERANS and abs(bb - ba) <= TOLERANS
        degerler = [f"{y}-{a:02d}", yuvarla(ab), yuvarla(aa), yuvarla(kb), yuvarla(ka), yuvarla(bb), yuvarla(ba),
                    "Dengeli" if tamam else "DENGESİZ"]
        for c, v in enumerate(degerler, 1):
            h = ws.cell(row=r, column=c, value=v)
            if 2 <= c <= 7:
                h.number_format = SAYI
        if not tamam:
            ws.cell(row=r, column=8).fill = HATA_DOLGU

    r += 2
    ws.cell(row=r, column=1, value="Ters bakiye kontrolü (her yılın son ayı, kapanış öncesi, ana hesap)").font = KALIN
    r += 1
    baslik_yaz(ws, ["Dönem", "Hesap Kodu", "Hesap Adı", "Olağan Yön", "Bakiye Yönü", "Bakiye Tutarı"], satir=r)
    ters_sayisi = 0
    for y in yillar:
        kum = sonuc["kumulatif"][(y, son_ay[y])]
        for kod in ana_kodlar:
            taraf = normal_taraf(kod)
            kb, ka = kum.get(kod, [SIFIR, SIFIR])
            net = kb - ka
            if taraf is None or abs(net) <= TOLERANS:
                continue
            gercek = "B" if net > 0 else "A"
            if gercek != taraf:
                r += 1
                ters_sayisi += 1
                for c, v in enumerate([f"{y}-{son_ay[y]:02d}", kod, hesaplar[kod]["ad"],
                                       "Borç" if taraf == "B" else "Alacak",
                                       "Borç" if gercek == "B" else "Alacak", yuvarla(abs(net))], 1):
                    h = ws.cell(row=r, column=c, value=v)
                    if c == 6:
                        h.number_format = SAYI
                ws.cell(row=r, column=5).fill = HATA_DOLGU
    if not ters_sayisi:
        r += 1
        ws.cell(row=r, column=1, value="Ters bakiye veren ana hesap yok.")

    r += 2
    ws.cell(row=r, column=1, value="Raporlardan çıkarılan yıl sonu kapanış maddeleri").font = KALIN
    if not kapanis_notlari:
        r += 1
        ws.cell(row=r, column=1, value="Kapanış maddesi bulunamadı.")
    for n in kapanis_notlari:
        r += 1
        ws.cell(row=r, column=1, value=n)

    r += 2
    ws.cell(row=r, column=1, value="Dosyalar").font = KALIN
    r += 1
    baslik_yaz(ws, ["Dosya", "Durum", "Format", "VKN/TCKN", "Dosya Dönemi", "Madde", "Satır", "Açıklama"], satir=r)
    for satir in okuyucu.dosya_raporu:
        if vkn and satir[3] and satir[3] != vkn:
            continue
        r += 1
        for c, v in enumerate(satir, 1):
            ws.cell(row=r, column=c, value=v)
        if satir[1] == "HATA":
            ws.cell(row=r, column=2).fill = HATA_DOLGU

    r += 2
    ws.cell(row=r, column=1, value="Uyarılar / Şematron benzeri kontroller").font = KALIN
    r += 1
    baslik_yaz(ws, ["Tür", "Dosya", "Yevmiye No", "Tarih", "Açıklama"], satir=r)
    if not okuyucu.uyarilar:
        r += 1
        ws.cell(row=r, column=1, value="Uyarı yok.")
    for u in okuyucu.uyarilar:
        r += 1
        for c, v in enumerate(u, 1):
            ws.cell(row=r, column=c, value=v)
    genislik_ayarla(ws, [34, 16, 16, 18, 22, 16, 16, 70])

    if analiz_sonuc is not None:
        finansal_analiz_yaz(wb, analiz_sonuc, list(kapanis_notlari), vkn)

    wb.save(cikis_yolu)


# ---------------------------------------------------------------------------
# Kapanış fişlerinin tespiti (tüm raporlar kapanış öncesi bakiyelerle yapılır)
# ---------------------------------------------------------------------------
def kapanis_isaretle(satirlar):
    """
    Yıl sonu kapanış maddelerini işaretler (s["kapanis"] = True) ve açıklama listesi döndürür.
    İşaretlenen maddeler hiçbir rapora (mizan, karşılaştırma, kontrol, analiz) girmez.
      * Gelir tablosu kapanışı: 690 veya 692 hesabının geçtiği maddeler.
      * Bilanço kapanışı: yılın son ayındaki maddeler sondan başa doğru taranır. Yalnızca
        1-5 sınıfı hesap içeren ve geçtiği her hesabı sıfıra indiren (o hesabın kapanış
        öncesi bakiyesini ters kayıtla kapatan, yıl sonunda sıfır kalan) maddeler kapanış
        sayılır. Kapanış birden fazla maddeye bölünmüş olsa da hepsi bulunur; ilk uymayan
        maddede tarama durur.
    """
    notlar = []
    maddeler = defaultdict(list)
    for s in satirlar:
        s["kapanis"] = False
        maddeler[(s["yil"], s["dosya"], s["yevmiye_no"])].append(s)

    def yaz(k, ms, tur):
        for s in ms:
            s["kapanis"] = True
        tarih = min(s["tarih"] for s in ms)
        notlar.append(f"{k[0]}: {k[2] or '?'} no'lu madde ({tarih}, {k[1]}) {tur} olarak tüm raporlardan çıkarıldı")

    gelir_kapanis = set()
    for k, ms in maddeler.items():
        if any(s["ana_kod"] in ("690", "692") for s in ms):
            gelir_kapanis.add(k)

    def sira(k):
        no = k[2]
        return (max(s["tarih"] for s in maddeler[k]), 0 if str(no).isdigit() else 1,
                int(no) if str(no).isdigit() else str(no))

    for y in sorted({k[0] for k in maddeler}):
        anahtarlar = sorted((k for k in maddeler if k[0] == y), key=sira)
        son_ay = max(s["tarih"] for k in anahtarlar for s in maddeler[k]).month
        # yıl sonu bakiyeleri (en alt kırılım hesap bazında)
        durum = defaultdict(lambda: SIFIR)
        for k in anahtarlar:
            for s in maddeler[k]:
                durum[s["alt_kod"] or s["ana_kod"]] += s["borc"] - s["alacak"]
        yil_sonu = dict(durum)
        bilanco = []
        for k in reversed(anahtarlar):
            ms = maddeler[k]
            if max(s["tarih"] for s in ms).month != son_ay:
                break
            net = defaultdict(lambda: SIFIR)
            for s in ms:
                net[s["alt_kod"] or s["ana_kod"]] += s["borc"] - s["alacak"]
            if k in gelir_kapanis:
                for h, v in net.items():
                    durum[h] -= v
                continue
            sadece_bilanco = all(s["ana_kod"][:1] in "12345" for s in ms)
            # Kapanış satırı hesabı sıfıra doğru götürür: yıl sonunda hesap sıfır, satır tutarı
            # kapanış öncesi bakiyenin tersi yönünde ve ondan büyük değil.
            kapatir = len(net) >= 2
            for h, v in net.items():
                once = durum[h] - v
                if (abs(yil_sonu.get(h, SIFIR)) > TOLERANS or abs(v) <= TOLERANS or abs(once) <= TOLERANS
                        or (v > 0) == (once > 0) or abs(v) > abs(once) + TOLERANS):
                    kapatir = False
                    break
            if not (sadece_bilanco and kapatir):
                break
            bilanco.append(k)
            for h, v in net.items():
                durum[h] -= v
        for k in anahtarlar:
            if k in gelir_kapanis:
                yaz(k, maddeler[k], "gelir tablosu kapanışı (690/692)")
        for k in reversed(bilanco):
            yaz(k, maddeler[k], "bilanço kapanış fişi")
    return notlar


# ---------------------------------------------------------------------------
# Finansal analiz sayfası (canlı Excel formülleri)
# ---------------------------------------------------------------------------
# (anahtar, etiket, açıklama, tanım)  tanım: [(alt, üst, işaret), ...] ya da "{A}+{B}" ifadesi
BILANCO_KALEMLERI = [
    ("BASLIK", "AKTİF (VARLIKLAR)"),
    ("HAZIR", "Hazır Değerler", "100-109", [(100, 109, 1)]),
    ("MK", "Menkul Kıymetler", "110-119", [(110, 119, 1)]),
    ("TALK", "Ticari Alacaklar (KV)", "120-129", [(120, 129, 1)]),
    ("DALK", "Diğer Alacaklar (KV)", "130-139", [(130, 139, 1)]),
    ("STOK", "Stoklar", "150-159", [(150, 159, 1)]),
    ("YYI", "Yıllara Yaygın İnşaat ve Onarım Maliyetleri", "170-179", [(170, 179, 1)]),
    ("GAAG", "Gelecek Aylara Ait Giderler ve Gelir Tahakkukları", "180-189", [(180, 189, 1)]),
    ("DDV", "Diğer Dönen Varlıklar", "190-199", [(190, 199, 1)]),
    ("DV", "DÖNEN VARLIKLAR", "100-199", [(100, 199, 1)]),
    ("TALU", "Ticari Alacaklar (UV)", "220-229", [(220, 229, 1)]),
    ("DALU", "Diğer Alacaklar (UV)", "230-239", [(230, 239, 1)]),
    ("MALIDV", "Mali Duran Varlıklar", "240-249", [(240, 249, 1)]),
    ("MDV", "Maddi Duran Varlıklar (net)", "250-259", [(250, 259, 1)]),
    ("MODV", "Maddi Olmayan Duran Varlıklar (net)", "260-269", [(260, 269, 1)]),
    ("OTV", "Özel Tükenmeye Tabi Varlıklar", "270-279", [(270, 279, 1)]),
    ("GYAG", "Gelecek Yıllara Ait Giderler ve Gelir Tahakkukları", "280-289", [(280, 289, 1)]),
    ("DDUV", "Diğer Duran Varlıklar", "290-299", [(290, 299, 1)]),
    ("DUV", "DURAN VARLIKLAR", "200-299", [(200, 299, 1)]),
    ("AKTIF", "AKTİF TOPLAMI", "Dönen + Duran Varlıklar", "{DV}+{DUV}"),
    ("BASLIK", "PASİF (KAYNAKLAR)"),
    ("KMALI", "Mali Borçlar (KV)", "300-309", [(300, 309, -1)]),
    ("KTB", "Ticari Borçlar (KV)", "320-329", [(320, 329, -1)]),
    ("KDB", "Diğer Borçlar (KV)", "330-339", [(330, 339, -1)]),
    ("KAV", "Alınan Avanslar (KV)", "340-349", [(340, 349, -1)]),
    ("KHAK", "Yıllara Yaygın İnşaat Hakediş Bedelleri", "350-359", [(350, 359, -1)]),
    ("KVER", "Ödenecek Vergi ve Diğer Yükümlülükler", "360-369", [(360, 369, -1)]),
    ("KKAR", "Borç ve Gider Karşılıkları (KV)", "370-379", [(370, 379, -1)]),
    ("KGAG", "Gelecek Aylara Ait Gelirler ve Gider Tahakkukları", "380-389", [(380, 389, -1)]),
    ("KDIG", "Diğer KV Yabancı Kaynaklar", "390-399", [(390, 399, -1)]),
    ("KVYK", "KISA VADELİ YABANCI KAYNAKLAR", "300-399", [(300, 399, -1)]),
    ("UMALI", "Mali Borçlar (UV)", "400-409", [(400, 409, -1)]),
    ("UTB", "Ticari Borçlar (UV)", "420-429", [(420, 429, -1)]),
    ("UDIG", "Diğer UV Yabancı Kaynaklar", "430-499", [(430, 499, -1)]),
    ("UVYK", "UZUN VADELİ YABANCI KAYNAKLAR", "400-499", [(400, 499, -1)]),
    ("SER", "Ödenmiş Sermaye", "500-509", [(500, 509, -1)]),
    ("SYED", "Sermaye Yedekleri", "520-529", [(520, 529, -1)]),
    ("KYED", "Kâr Yedekleri", "540-549", [(540, 549, -1)]),
    ("GYK", "Geçmiş Yıllar Kârları", "570-579", [(570, 579, -1)]),
    ("GYZ", "Geçmiş Yıllar Zararları (-)", "580-589", [(580, 589, -1)]),
    ("DNK", "Dönem Net Kârı / Zararı (590-591 hesabı)", "590-599", [(590, 599, -1)]),
    ("CARI", "Cari Dönem Kârı (kapatılmamış gelir-gider hesapları)", "−(600-799 net bakiye)", [(600, 799, -1)]),
    ("OZ", "ÖZKAYNAKLAR", "500-599 + cari dönem kârı", [(500, 599, -1), (600, 799, -1)]),
    ("YK", "YABANCI KAYNAKLAR", "KVYK + UVYK", "{KVYK}+{UVYK}"),
    ("PASIF", "PASİF TOPLAMI", "KVYK + UVYK + Özkaynaklar", "{KVYK}+{UVYK}+{OZ}"),
    ("BFARK", "Kontrol: Aktif − Pasif (0 olmalı)", "Aktif − Pasif", "{AKTIF}-{PASIF}"),
]

GELIR_KALEMLERI = [
    ("BASLIK", "GELİR TABLOSU (yılın ilk veri ayından kümülatif)"),
    ("BRSAT", "Brüt Satışlar", "600-602", [(600, 602, -1)]),
    ("SIND", "Satış İndirimleri (-)", "610-612", [(610, 612, 1)]),
    ("NS", "NET SATIŞLAR", "Brüt Satışlar − Satış İndirimleri", "{BRSAT}-{SIND}"),
    ("SMM", "Satışların Maliyeti (-)", "620-623", [(620, 623, 1)]),
    ("BSK", "BRÜT SATIŞ KÂRI", "Net Satışlar − SMM", "{NS}-{SMM}"),
    ("FGID", "Faaliyet Giderleri (-)", "630-632 + 750-772 (7/A gider hesapları)", [(630, 632, 1), (750, 772, 1)]),
    ("EFK", "ESAS FAALİYET KÂRI", "Brüt Satış Kârı − Faaliyet Giderleri", "{BSK}-{FGID}"),
    ("DOGEL", "Diğer Faaliyetlerden Olağan Gelir ve Kârlar", "640-649", [(640, 649, -1)]),
    ("DOGID", "Diğer Faaliyetlerden Olağan Gider ve Zararlar (-)", "650-659", [(650, 659, 1)]),
    ("FIN", "Finansman Giderleri (-)", "660-661 + 780-782", [(660, 661, 1), (780, 782, 1)]),
    ("OLK", "OLAĞAN KÂR", "EFK + Diğer Gelir − Diğer Gider − Finansman Gid.", "{EFK}+{DOGEL}-{DOGID}-{FIN}"),
    ("ODGEL", "Olağandışı Gelir ve Kârlar", "670-679", [(670, 679, -1)]),
    ("ODGID", "Olağandışı Gider ve Zararlar (-)", "680-689", [(680, 689, 1)]),
    ("VOK", "DÖNEM KÂRI (VERGİ ÖNCESİ)", "Olağan Kâr + Olağandışı Gelir − Olağandışı Gider", "{OLK}+{ODGEL}-{ODGID}"),
    ("VERGI", "Dönem Kârı Vergi ve Yasal Yük. Karşılıkları (-)", "691", [(691, 691, 1)]),
    ("NK", "DÖNEM NET KÂRI", "Vergi Öncesi Kâr − Vergi", "{VOK}-{VERGI}"),
    ("FVOK", "FVÖK (EBIT)", "Vergi Öncesi Kâr + Finansman Giderleri", "{VOK}+{FIN}"),
    ("GFARK", "Kontrol: Cari Dönem Kârı − Net Kâr (0 olmalı)", "Fark varsa 7/A üretim maliyet (710-742) veya 790 hesaplarından gelir", "{CARI}-{NK}"),
]

# (anahtar, etiket, formül açıklaması, literatür ölçütü, ifade, biçim)
# {YF} = yıllıklaştırma katsayısı (12 / ay sayısı)
ORANLAR = [
    ("BASLIK", "1. LİKİDİTE ORANLARI"),
    ("CARI_O", "Cari Oran", "Dönen Varlıklar / KVYK", "1,5 – 2,0", "{DV}/{KVYK}", "x"),
    ("ASIT", "Asit-Test Oranı", "(Dönen Varlıklar − Stoklar) / KVYK", "≈ 1,0", "({DV}-{STOK})/{KVYK}", "x"),
    ("LIK", "Likidite Oranı (dar)", "(Hazır Değ. + Menkul Kıy. + Tic. Alacak + Diğer Alacak) / KVYK", "≥ 1,0",
     "({HAZIR}+{MK}+{TALK}+{DALK})/{KVYK}", "x"),
    ("NAKIT", "Nakit Oranı", "(Hazır Değerler + Menkul Kıymetler) / KVYK", "≥ 0,20", "({HAZIR}+{MK})/{KVYK}", "x"),
    ("NIS", "Net İşletme Sermayesi (TL)", "Dönen Varlıklar − KVYK", "> 0", "{DV}-{KVYK}", "tl"),
    ("STBAG", "Stoklara Bağımlılık Oranı", "(KVYK − (Hazır Değ. + Menkul Kıy.)) / Stoklar", "düşük olması iyi",
     "({KVYK}-({HAZIR}+{MK}))/{STOK}", "x"),
    ("STDV", "Stoklar / Dönen Varlıklar", "Stoklar / Dönen Varlıklar", "sektöre göre", "{STOK}/{DV}", "%"),
    ("TADV", "Ticari Alacaklar / Dönen Varlıklar", "Ticari Alacaklar (KV) / Dönen Varlıklar", "sektöre göre", "{TALK}/{DV}", "%"),
    ("HZDV", "Hazır Değerler / Dönen Varlıklar", "Hazır Değerler / Dönen Varlıklar", "sektöre göre", "{HAZIR}/{DV}", "%"),
    ("DVAK", "Dönen Varlıklar / Aktif Toplamı", "Dönen Varlıklar / Aktif", "sektöre göre", "{DV}/{AKTIF}", "%"),

    ("BASLIK", "2. FİNANSAL YAPI (KALDIRAÇ) ORANLARI"),
    ("KALD", "Kaldıraç Oranı", "(KVYK + UVYK) / Aktif", "≤ %50", "{YK}/{AKTIF}", "%"),
    ("OZAK", "Özkaynak / Aktif Toplamı", "Özkaynaklar / Aktif", "≥ %50", "{OZ}/{AKTIF}", "%"),
    ("OZYK", "Özkaynak / Yabancı Kaynaklar", "Özkaynaklar / (KVYK + UVYK)", "≥ 1,0", "{OZ}/{YK}", "x"),
    ("BOZ", "Borç / Özkaynak (D/E)", "(KVYK + UVYK) / Özkaynaklar", "≤ 1,0", "{YK}/{OZ}", "x"),
    ("OZC", "Özkaynak Çarpanı", "Aktif / Özkaynaklar", "düşük = az borç", "{AKTIF}/{OZ}", "x"),
    ("KVP", "KVYK / Pasif Toplamı", "KVYK / Pasif", "≤ %33", "{KVYK}/{PASIF}", "%"),
    ("UVP", "UVYK / Pasif Toplamı", "UVYK / Pasif", "sektöre göre", "{UVYK}/{PASIF}", "%"),
    ("KVYKYK", "KVYK / Yabancı Kaynaklar", "KVYK / (KVYK + UVYK)", "sektöre göre", "{KVYK}/{YK}", "%"),
    ("MDVOZ", "Maddi Duran Varlıklar / Özkaynak", "MDV (net) / Özkaynaklar", "≤ 1,0", "{MDV}/{OZ}", "x"),
    ("DUVOZ", "Duran Varlıklar / Özkaynak", "Duran Varlıklar / Özkaynaklar", "≤ 1,0", "{DUV}/{OZ}", "x"),
    ("DUVDS", "Duran Varlıklar / Devamlı Sermaye", "Duran Varlıklar / (UVYK + Özkaynaklar)", "≤ 1,0", "{DUV}/({UVYK}+{OZ})", "x"),
    ("DUVAK", "Duran Varlıklar / Aktif Toplamı", "Duran Varlıklar / Aktif", "sektöre göre", "{DUV}/{AKTIF}", "%"),
    ("FBAK", "Finansal Borçlar / Aktif", "(Mali Borçlar KV + UV) / Aktif", "sektöre göre", "({KMALI}+{UMALI})/{AKTIF}", "%"),
    ("NFB", "Net Finansal Borç (TL)", "(Mali Borçlar KV + UV) − (Hazır Değ. + Menkul Kıy.)", "düşük olması iyi",
     "{KMALI}+{UMALI}-{HAZIR}-{MK}", "tl"),
    ("NFBOZ", "Net Finansal Borç / Özkaynak", "Net Finansal Borç / Özkaynaklar", "≤ 1,0", "{NFB}/{OZ}", "x"),
    ("FKO", "Faiz Karşılama Oranı", "FVÖK / Finansman Giderleri", "≥ 3,0", "{FVOK}/{FIN}", "x"),

    ("BASLIK", "3. FAALİYET (DEVİR HIZI) ORANLARI  — akım kalemler 12/ay sayısı ile yıllıklaştırılır, stoklar dönem sonu bakiyedir"),
    ("ADH", "Alacak Devir Hızı", "(Net Satışlar × 12/Ay) / Ticari Alacaklar (KV)", "yüksek olması iyi", "{NS}*{YF}/{TALK}", "x"),
    ("TAHS", "Ortalama Tahsil Süresi (gün)", "365 / Alacak Devir Hızı", "kısa olması iyi", "365/{ADH}", "gun"),
    ("SDH", "Stok Devir Hızı", "(SMM × 12/Ay) / Stoklar", "yüksek olması iyi", "{SMM}*{YF}/{STOK}", "x"),
    ("STGUN", "Stokta Kalma Süresi (gün)", "365 / Stok Devir Hızı", "kısa olması iyi", "365/{SDH}", "gun"),
    ("BDH", "Ticari Borç Devir Hızı", "(SMM × 12/Ay) / Ticari Borçlar (KV)  [alışlar yerine SMM]", "sektöre göre",
     "{SMM}*{YF}/{KTB}", "x"),
    ("BOGUN", "Borç Ödeme Süresi (gün)", "365 / Ticari Borç Devir Hızı", "tahsil süresinden uzun olması iyi", "365/{BDH}", "gun"),
    ("FDON", "Faaliyet Döngüsü (gün)", "Tahsil Süresi + Stokta Kalma Süresi", "kısa olması iyi", "{TAHS}+{STGUN}", "gun"),
    ("NDS", "Nakit Dönüşüm Süresi (gün)", "Faaliyet Döngüsü − Borç Ödeme Süresi", "kısa olması iyi", "{FDON}-{BOGUN}", "gun"),
    ("AKDH", "Aktif Devir Hızı", "(Net Satışlar × 12/Ay) / Aktif", "yüksek olması iyi", "{NS}*{YF}/{AKTIF}", "x"),
    ("DVDH", "Dönen Varlık Devir Hızı", "(Net Satışlar × 12/Ay) / Dönen Varlıklar", "yüksek olması iyi", "{NS}*{YF}/{DV}", "x"),
    ("DUVDH", "Duran Varlık Devir Hızı", "(Net Satışlar × 12/Ay) / Duran Varlıklar", "yüksek olması iyi", "{NS}*{YF}/{DUV}", "x"),
    ("MDVDH", "Maddi Duran Varlık Devir Hızı", "(Net Satışlar × 12/Ay) / MDV (net)", "yüksek olması iyi", "{NS}*{YF}/{MDV}", "x"),
    ("OZDH", "Özkaynak Devir Hızı", "(Net Satışlar × 12/Ay) / Özkaynaklar", "yüksek olması iyi", "{NS}*{YF}/{OZ}", "x"),
    ("NISDH", "Net İşletme Sermayesi Devir Hızı", "(Net Satışlar × 12/Ay) / NİS", "yüksek olması iyi", "{NS}*{YF}/{NIS}", "x"),
    ("KASADH", "Hazır Değer Devir Hızı", "(Net Satışlar × 12/Ay) / Hazır Değerler", "sektöre göre", "{NS}*{YF}/{HAZIR}", "x"),

    ("BASLIK", "4. KÂRLILIK ORANLARI"),
    ("BKM", "Brüt Kâr Marjı", "Brüt Satış Kârı / Net Satışlar", "yüksek olması iyi", "{BSK}/{NS}", "%"),
    ("EFKM", "Esas Faaliyet Kâr Marjı", "Esas Faaliyet Kârı / Net Satışlar", "yüksek olması iyi", "{EFK}/{NS}", "%"),
    ("FVOKM", "FVÖK Marjı", "FVÖK / Net Satışlar", "yüksek olması iyi", "{FVOK}/{NS}", "%"),
    ("VOKM", "Vergi Öncesi Kâr Marjı", "Vergi Öncesi Kâr / Net Satışlar", "yüksek olması iyi", "{VOK}/{NS}", "%"),
    ("NKM", "Net Kâr Marjı", "Dönem Net Kârı / Net Satışlar", "yüksek olması iyi", "{NK}/{NS}", "%"),
    ("SMMNS", "SMM / Net Satışlar", "Satışların Maliyeti / Net Satışlar", "düşük olması iyi", "{SMM}/{NS}", "%"),
    ("FGNS", "Faaliyet Giderleri / Net Satışlar", "Faaliyet Giderleri / Net Satışlar", "düşük olması iyi", "{FGID}/{NS}", "%"),
    ("FINNS", "Finansman Giderleri / Net Satışlar", "Finansman Giderleri / Net Satışlar", "düşük olması iyi", "{FIN}/{NS}", "%"),
    ("ROA", "Aktif Kârlılığı (ROA)", "(Net Kâr × 12/Ay) / Aktif", "enflasyonun üstünde", "{NK}*{YF}/{AKTIF}", "%"),
    ("ROE", "Özkaynak Kârlılığı (ROE)", "(Net Kâr × 12/Ay) / Özkaynaklar", "enflasyonun ve faizin üstünde", "{NK}*{YF}/{OZ}", "%"),
    ("EKR", "Ekonomik Rantabilite", "(FVÖK × 12/Ay) / Aktif", "borçlanma faizinin üstünde", "{FVOK}*{YF}/{AKTIF}", "%"),
    ("ROCE", "Kullanılan Sermaye Kârlılığı (ROCE)", "(FVÖK × 12/Ay) / (Aktif − KVYK)", "yüksek olması iyi",
     "{FVOK}*{YF}/({AKTIF}-{KVYK})", "%"),
    ("DPROA", "DuPont ROA", "Net Kâr Marjı × Aktif Devir Hızı", "= ROA", "{NKM}*{AKDH}", "%"),
    ("DPROE", "DuPont ROE", "Net Kâr Marjı × Aktif Devir Hızı × Özkaynak Çarpanı", "= ROE", "{NKM}*{AKDH}*{OZC}", "%"),

    ("BASLIK", "5. İFLAS RİSKİ — ALTMAN Z'' (halka açık olmayan şirketler için)"),
    ("X1", "X1 = Net İşletme Sermayesi / Aktif", "NİS / Aktif", "", "{NIS}/{AKTIF}", "x"),
    ("X2", "X2 = Birikmiş Kârlar / Aktif", "(Kâr Yedekleri + Geçmiş Yıl Kârları − Zararları) / Aktif", "", "({KYED}+{GYK}+{GYZ})/{AKTIF}", "x"),
    ("X3", "X3 = FVÖK (yıllık) / Aktif", "(FVÖK × 12/Ay) / Aktif", "", "{FVOK}*{YF}/{AKTIF}", "x"),
    ("X4", "X4 = Özkaynak / Yabancı Kaynaklar", "Özkaynaklar / (KVYK + UVYK)", "", "{OZ}/{YK}", "x"),
    ("ZSKOR", "Altman Z'' Skoru", "6,56·X1 + 3,26·X2 + 6,72·X3 + 1,05·X4", "> 2,60 güvenli · 1,10–2,60 gri · < 1,10 riskli",
     "6.56*{X1}+3.26*{X2}+6.72*{X3}+1.05*{X4}", "x"),
]

YATAY_KALEMLER = ["HAZIR", "TALK", "STOK", "DV", "MDV", "DUV", "AKTIF", "KVYK", "UVYK", "OZ",
                  "NS", "SMM", "BSK", "FGID", "EFK", "FIN", "VOK", "NK"]

BICIMLER = {"x": "0.00", "%": "0.0%", "gun": '0" gün"', "tl": SAYI}


def finansal_analiz_yaz(wb, sonuc, kapanis_notlari, vkn):
    donemler = sonuc["donemler"]
    hesaplar = sonuc["hesaplar"]
    ana_kodlar = [k for k, v in hesaplar.items() if v["seviye"] == 0]

    # --- Analiz_Veri: kapanış öncesi ana hesap net bakiyeleri --------------
    veri = wb.create_sheet("Analiz_Veri")  # dönem mizanlarıyla aynı, kapanış hariç bakiyeler
    veri.append(["Kod", "Hesap Adı"] + [f"{y}-{a:02d}" for y, a in donemler])
    for c in range(1, len(donemler) + 3):
        veri.cell(row=1, column=c).font = KALIN
    for kod in ana_kodlar:
        satir = [int(kod) if kod.isdigit() else kod, hesaplar[kod]["ad"]]
        for d in donemler:
            kb, ka = sonuc["kumulatif"][d].get(kod, [SIFIR, SIFIR])
            satir.append(yuvarla(kb - ka))
        veri.append(satir)
        for c in range(3, len(donemler) + 3):
            veri.cell(row=veri.max_row, column=c).number_format = SAYI
    veri.freeze_panes = "C2"
    genislik_ayarla(veri, [8, 40] + [15] * len(donemler))

    # --- Finansal_Analiz ------------------------------------------------------
    ws = wb.create_sheet("Finansal_Analiz", 1)
    ws["A1"] = "FİNANSAL ANALİZ" + (f"   VKN: {vkn}" if vkn else "")
    ws["A1"].font = Font(bold=True, size=13)
    ws["A2"] = ("Tüm hücreler Analiz_Veri sayfasına bağlı canlı formüllerdir. Bakiyeler yılın ilk veri ayından kümülatif ve "
                "yıl sonu kapanış fişleri hariçtir. Akım kalemler (satış, SMM, kâr) devir hızı ve kârlılık "
                "oranlarında 12/ay katsayısıyla yıllıklaştırılır.")
    ws["A2"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=3 + len(donemler))
    ws.row_dimensions[2].height = 45

    ILK = 4  # ilk dönem sütunu (D)
    baslik_yaz(ws, ["Kalem / Oran", "Formül / Hesap Aralığı", "Literatür Ölçütü"] +
               [f"{y}-{a:02d}" for y, a in donemler], satir=4)

    r = 5
    ws.cell(row=r, column=1, value="Ay sayısı (yılın ilk veri ayından)")
    ws.cell(row=r, column=2, value="Dönem ayı − yılın ilk veri ayı + 1")
    ilk_ay = {}
    for (y, a) in donemler:
        ilk_ay.setdefault(y, a)
    for i, (y, a) in enumerate(donemler):
        ws.cell(row=r, column=ILK + i, value=a - ilk_ay[y] + 1)
    ay_satiri = r
    r += 1
    ws.cell(row=r, column=1, value="Yıllıklaştırma katsayısı (12/Ay)")
    ws.cell(row=r, column=2, value="12 / Ay sayısı")
    for i in range(len(donemler)):
        h = ws.cell(row=r, column=ILK + i, value=f"=12/{get_column_letter(ILK + i)}{ay_satiri}")
        h.number_format = "0.00"
    yf_satiri = r
    r += 1

    satir_no = {}

    def ref(anahtar, i):
        if anahtar == "YF":
            return f"{get_column_letter(ILK + i)}{yf_satiri}"
        return f"{get_column_letter(ILK + i)}{satir_no[anahtar]}"

    def ifade_coz(ifade, i):
        return re.sub(r"\{(\w+)\}", lambda m: ref(m.group(1), i), ifade)

    def bolum_basligi(metin_):
        nonlocal r
        r += 1
        h = ws.cell(row=r, column=1, value=metin_)
        h.font = BASLIK_FONT
        for c in range(1, ILK + len(donemler)):
            ws.cell(row=r, column=c).fill = BASLIK_DOLGU
        r += 1

    def kalem_yaz(tanimlar):
        nonlocal r
        for t in tanimlar:
            if t[0] == "BASLIK":
                bolum_basligi(t[1])
                continue
            anahtar, etiket, aciklama, tanim = t
            satir_no[anahtar] = r
            toplam_mi = etiket.isupper() or anahtar in ("BFARK", "GFARK", "FVOK")
            ws.cell(row=r, column=1, value=etiket).font = KALIN if toplam_mi else Font()
            ws.cell(row=r, column=2, value=aciklama)
            for i in range(len(donemler)):
                vcol = get_column_letter(3 + i)  # Analiz_Veri dönem sütunu
                if isinstance(tanim, str):
                    f = "=" + ifade_coz(tanim, i)
                else:
                    parcalar = []
                    for alt, ust, isaret in tanim:
                        p = (f'SUMIFS(Analiz_Veri!{vcol}:{vcol},Analiz_Veri!$A:$A,">={alt}",'
                             f'Analiz_Veri!$A:$A,"<={ust}")')
                        parcalar.append(("-" if isaret < 0 else "+") + p)
                    f = "=" + "".join(parcalar).lstrip("+")
                h = ws.cell(row=r, column=ILK + i, value=f)
                h.number_format = SAYI
                if toplam_mi:
                    h.font = KALIN
                    h.fill = ANA_DOLGU
            r += 1

    kalem_yaz(BILANCO_KALEMLERI)
    kalem_yaz(GELIR_KALEMLERI)

    for t in ORANLAR:
        if t[0] == "BASLIK":
            bolum_basligi(t[1])
            continue
        anahtar, etiket, aciklama, olcut, ifade, bicim = t
        satir_no[anahtar] = r
        ws.cell(row=r, column=1, value=etiket).font = KALIN if anahtar == "ZSKOR" else Font()
        ws.cell(row=r, column=2, value=aciklama)
        ws.cell(row=r, column=3, value=olcut)
        for i in range(len(donemler)):
            h = ws.cell(row=r, column=ILK + i, value=f'=IFERROR({ifade_coz(ifade, i)},"")')
            h.number_format = BICIMLER[bicim]
        r += 1
    # Z skoru yorumu
    ws.cell(row=r, column=1, value="Altman Z'' Yorumu")
    for i in range(len(donemler)):
        z = ref("ZSKOR", i)
        ws.cell(row=r, column=ILK + i,
                value=f'=IF({z}="","",IF({z}>2.6,"Güvenli",IF({z}>=1.1,"Gri bölge","Riskli")))')
    r += 1

    # --- Dikey analiz ---------------------------------------------------------
    bolum_basligi("6. DİKEY ANALİZ — bilanço kalemleri Aktif Toplamına, gelir tablosu kalemleri Net Satışlara oranı")
    for tanimlar, payda in ((BILANCO_KALEMLERI, "AKTIF"), (GELIR_KALEMLERI, "NS")):
        for t in tanimlar:
            if t[0] in ("BASLIK", "BFARK", "GFARK", "CARI"):
                continue
            ws.cell(row=r, column=1, value=f"{t[1]} %")
            ws.cell(row=r, column=2, value=f"{t[1]} / {'Aktif Toplamı' if payda == 'AKTIF' else 'Net Satışlar'}")
            for i in range(len(donemler)):
                h = ws.cell(row=r, column=ILK + i, value=f'=IFERROR({ref(t[0], i)}/{ref(payda, i)},"")')
                h.number_format = "0.0%"
            r += 1

    # --- Yatay analiz ---------------------------------------------------------
    bolum_basligi("7. YATAY ANALİZ — önceki yılın aynı ayına göre değişim (önceki yıl verisi yoksa boş)")
    sutun = {d: i for i, d in enumerate(donemler)}
    etiketler = {t[0]: t[1] for t in BILANCO_KALEMLERI + GELIR_KALEMLERI if t[0] != "BASLIK"}
    for anahtar in YATAY_KALEMLER:
        ws.cell(row=r, column=1, value=f"{etiketler[anahtar]} Δ%")
        ws.cell(row=r, column=2, value="(Bu dönem − Geçen yıl aynı dönem) / |Geçen yıl aynı dönem|")
        for i, (y, a) in enumerate(donemler):
            j = sutun.get((y - 1, a))
            if j is None:
                continue
            cur, prev = ref(anahtar, i), ref(anahtar, j)
            h = ws.cell(row=r, column=ILK + i, value=f'=IFERROR(({cur}-{prev})/ABS({prev}),"")')
            h.number_format = "0.0%"
        r += 1
    bolum_basligi("7b. YATAY ANALİZ — önceki aya göre değişim (aynı yıl içinde)")
    for anahtar in YATAY_KALEMLER:
        ws.cell(row=r, column=1, value=f"{etiketler[anahtar]} aylık Δ%")
        ws.cell(row=r, column=2, value="(Bu ay − Önceki ay) / |Önceki ay|")
        for i, (y, a) in enumerate(donemler):
            j = sutun.get((y, a - 1))
            if j is None:
                continue
            cur, prev = ref(anahtar, i), ref(anahtar, j)
            h = ws.cell(row=r, column=ILK + i, value=f'=IFERROR(({cur}-{prev})/ABS({prev}),"")')
            h.number_format = "0.0%"
        r += 1

    # --- Notlar ---------------------------------------------------------------
    r += 1
    ws.cell(row=r, column=1, value="NOTLAR VE SINIRLAMALAR").font = KALIN
    notlar = [
        "Kapanış fişleri: Yıl sonu kapanış maddeleri (690/692 ve bilanço kapanışı) tüm sayfalardan çıkarılmıştır.",
        *kapanis_notlari,
        "Ortalama bakiye yerine dönem sonu bakiyesi kullanılmıştır (açılış bakiyesi yıl içi kümülatif içinde olduğu için).",
        "Ticari borç devir hızında 'alışlar' mizandan doğrudan çıkmadığı için SMM kullanılmıştır.",
        "FAVÖK, nakit akış oranları ve piyasa oranları (F/K, PD/DD) mizandan hesaplanamaz: amortisman gideri, nakit akış tablosu ve hisse fiyatı gerekir.",
        "Yıl içi aylarda yıllıklaştırma mevsimselliği dikkate almaz; kesin karşılaştırma için yıl sonu (12. ay) sütunlarını kullanın.",
        "Ters bakiyeli hesaplar (Ozet_Kontrol sayfası) oranları anlamsız kılabilir; önce onları düzeltin.",
        "Payda sıfır olduğunda hücre boş bırakılır.",
    ]
    for n in notlar:
        r += 1
        ws.cell(row=r, column=1, value="• " + n)

    ws.freeze_panes = ws.cell(row=5, column=ILK)
    genislik_ayarla(ws, [50, 58, 30] + [15] * len(donemler))


# ---------------------------------------------------------------------------
def main():
    p = argparse.ArgumentParser(description="E-defter yevmiye XML'lerinden yıl/ay bazlı mizan üretir.")
    p.add_argument("--giris", default=VARSAYILAN_GIRIS, help="XML/ZIP dosyalarının klasörü (alt klasörler dahil)")
    p.add_argument("--cikis", default=VARSAYILAN_CIKIS, help="Excel çıktı klasörü")
    args = p.parse_args()

    if not os.path.isdir(args.giris):
        print(f"Giriş klasörü bulunamadı: {args.giris}")
        return 1
    os.makedirs(args.cikis, exist_ok=True)

    print(f"Giriş klasörü: {args.giris}")
    okuyucu = Okuyucu()
    okuyucu.oku(args.giris)
    okuyucu.sira_kontrolu()

    if not okuyucu.satirlar:
        print("Okunabilir yevmiye kaydı bulunamadı.")
        return 1

    vkn_gruplari = defaultdict(list)
    for s in okuyucu.satirlar:
        vkn_gruplari[s["vkn"]].append(s)
    if len(vkn_gruplari) > 1:
        print(f"UYARI: {len(vkn_gruplari)} farklı VKN/TCKN bulundu, her biri için ayrı dosya üretilecek.")

    for vkn, satirlar in vkn_gruplari.items():
        # Yıl sonu kapanış fişleri hesapları ters kayıtla sıfırladığı için hiçbir rapora alınmaz.
        kapanis_notlari = kapanis_isaretle(satirlar)
        rapor_satirlari = [x for x in satirlar if not x["kapanis"]]
        if not rapor_satirlari:
            print(f"VKN {vkn or '-'}: kapanış fişleri dışında hareket yok, atlandı.")
            continue
        sonuc = mizan_hesapla(rapor_satirlari)
        ad = f"Mizan_{vkn}.xlsx" if vkn else "3_Yillik_Aylik_Karsilastirmali_Mizan.xlsx"
        yol = os.path.join(args.cikis, ad)
        excel_yaz(sonuc, okuyucu, rapor_satirlari, yol, vkn, sonuc, kapanis_notlari)
        for n in kapanis_notlari:
            print(f"  {n}")
        print(f"\nMizan kaydedildi: {yol}")
        print(f"  Dönemler: {', '.join(f'{y}-{a:02d}' for y, a in sonuc['donemler'])}")

    if okuyucu.uyarilar:
        print(f"\n{len(okuyucu.uyarilar)} uyarı var, ayrıntılar 'Ozet_Kontrol' sayfasında.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
