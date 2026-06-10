"""
veri.py — Mukayese Veri Dosyasi
================================
Claude bu sablonu kullanarak proje klasorune veri.py yazar.
excel_generator.py bu dosyayi arguman olarak alir.

Kullanim:
    python excel_generator.py "KLASOR_YOLU/veri.py"

CIKTI yolunda Turkce karakter varsa unicode escape kullan:
    u -> \u00fc   s -> \u015f   g -> \u011f
    Ornek: "C:/Users/.../Masa\u00fcst\u00fc/..."
"""

CIKTI      = r"KLASOR_YOLU\Mukayese_TARIH.xlsx"   # <- DEGISTIR
KUR_TARIHI = "GG.AA.YYYY"                          # <- DEGISTIR (veya "Tum teklifler USD")
RFQ_ADI    = "RFQ Adi"                             # <- DEGISTIR

# Kurlar: 1 birim yabanci para = kac USD
# HEDEF DAIMA USD. Tum teklifler USD ise sadece {"USD": 1.0} yeter.
# USD disinda birim varsa kurlar CANLI cekilir (Adim 4) — ASLA tahmin/1:1 yok.
# Deger = 1/(1 USD = X birim). Ornek: 1 USD = 0.92 EUR -> KUR["EUR"] = 1/0.92 = 1.0870
KUR = {
    "USD": 1.0,
    # "EUR": 1.0870,   # canli cekilen kurdan
    # "TRY": 0.0217,
    # "GBP": 1.2690,
}

# RFQ kalemleri — PDF/Excel'den cikarilan siraya gore
rfq_items = [
    # {"item": 1,  "spec": "Aciklama (P/N varsa dahil et)", "qty": 4,  "unit": "EA"},
    # {"item": 2,  "spec": "Aciklama",                      "qty": 10, "unit": "SET"},
]

# Tedarikçiler
# color sirasi: D9E1F2 -> E2EFDA -> FFF2CC -> FCE4D6 -> EAD1DC
# prices: {rfq_item_no: birim_fiyat_orijinal_para} — teklif verilmeyenler None
suppliers = [
    # {
    #     "name":      "KisaAd",           # sutun basliginda gorununur
    #     "full_name": "Tam Firma Adi",
    #     "color":     "D9E1F2",
    #     "currency":  "USD",              # bu firmanin VARSAYILAN para birimi
    #     # Opsiyonel — firma kalem bazinda farkli birim kullaniyorsa (USD+EUR+TL+GBP):
    #     # "item_currency": {4: "USD", 11: "EUR", 12: "TRY"},  # istisna kalemler
    #     #   -> manuel cevirme YOK; script her kalemi kendi biriminden USD'ye cevirir.
    #     #   -> KUR dict'inde gecen tum birimler bulunmali.
    #     "prices": {
    #         1: 100.00,    # her fiyat KENDI orijinal biriminde yazilir (cevirme yok)
    #         2: None,      # N/A — teklif verilmemis
    #     },
    #     "delivery": "6 to 8 Weeks",       # varsayilan teslim suresi (tum kalemler)
    #     # Opsiyonel: kalem bazli farkli teslim sureleri
    #     # "delivery_times": {
    #     #     3: "Stokta / 1-2 Gun",     # kalem 3 icin ozel sure
    #     #     7: "8-10 Hafta",           # kalem 7 icin ozel sure
    #     # },                              # eksik kalemler "delivery"'e duser
    #     # Opsiyonel: REMARKS sutunu (4. sutun) — rulman markasi, firma ek bilgisi vb.
    #     # "remarks": "Tum kalemler SKF marka",   # varsayilan (tum kalemler icin)
    #     # "item_remarks": {                       # kalem bazli aciklama (override)
    #     #     1: "FAG NJ marka, orijinal",
    #     #     3: "SKF muadil, 4-6 hafta dogrulama gerekiyor",
    #     #     7: "Uretimden kalkti — muadil onerildi",
    #     # },                                       # eksik kalemler "remarks"'e duser
    #     "payment":  "100% T/T Advance",
    #     "incoterm": "EXW China",
    #     "location": "China",
    #     # Opsiyonel: EK UCRETLER — ambalaj/navlun/sigorta vb. Grand Total'a EKLENIR.
    #     # En altta "Ek Ucretler" satirinda: Toplam sutununda tutar, Remarks'ta amac.
    #     # "extra_costs": [
    #     #     {"label": "Ambalaj ucreti (Packing)", "amount": 500.0},          # supplier currency
    #     #     {"label": "Navlun+Sigorta (CIF)",     "amount": 1787.0, "currency": "USD"},
    #     # ],
    # },
]

# ── Opsiyonel: Anomali Notlari ────────────────────────────────────────────────
# Bu degisken yoksa Excel'de "Anomaliler & Notlar" blogu basılmaz.
# Para birimi farklıysa excel_generator.py otomatik not ekler — buraya yazma.
# Satir basinda sembol: ⚠ anomali/uyari   ℹ bilgi
NOTLAR = [
    # "⚠ FIRMA – Kalem N: X adet teklif verilmis; RFQ miktari (Y adet) esas alindi.",
    # "⚠ FIRMA – Kalem N (aciklama): RFQ disi kalem, toplamdan cikarildi.",
    # "⚠ FIRMA – Ambalaj ucreti $XXX; Grand Total'a dahil edilmistir.",
    # "⚠ FIRMA – Firma toplami $X,XXX; hesaplanan $X,XXX. Hesaplanan deger kullanildi.",
    # "ℹ FIRMA – Fiyatlar XX gun icin gecerlidir.",
    # "ℹ FIRMA – MOQ: N adet; RFQ miktari altinda.",
]

# ── Opsiyonel: Yapay Zeka Analizi ─────────────────────────────────────────────
# Bu degisken yoksa "Yapay Zeka Analizi" blogu basılmaz.
# Her madde ayri satirda • ile gosterilir.
# Icermesi gerekenler: fiyat araliği + %, incoterm farki (EXW maliyeti),
# odeme riski, teslimat suresi karsilastirmasi, N/A analizi, genel tavsiye.
AI_ANALIZ = [
    # "Fiyat araligi: $X,XXX (FirmaA) → $X,XXX (FirmaB), fark %XX.",
    # "EXW teklif veren firmalar nakliye maliyetini icermiyor; nakliye farki goz onunde bulundurulmali.",
    # "Odeme riski: FirmaA pesin odeme istiyor.",
    # "Teslimat: FirmaB en hizli (X is gunu); FirmaC en uzun (X hafta).",
    # "Tavsiye: FirmaX fiyat-sart-sure dengesi acisindan one cikiyor.",
]
