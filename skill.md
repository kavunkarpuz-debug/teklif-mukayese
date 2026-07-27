---
name: teklif-mukayese
description: Birden fazla tedarikçi teklifini analiz edip renkli, formüllü, tek para birimli Excel mukayese tablosu oluşturur. PDF, Excel, Word ve Outlook MSG (.msg) formatlarını destekler. Mail gövdesine yazılmış teklifleri de okur. Günlük kur ile otomatik dönüşüm yapar.
---

# /teklif-mukayese Skill

Güney Yıldızı Petrol (GYP) için tedarikçi tekliflerini karşılaştırır.

**Script dosyaları (skill klasöründe):**
- `pdf_reader.py` — PDF, Excel, Word (.docx) ve Outlook MSG (.msg) okur; çıktısı ham metin
- `excel_generator.py` — Excel üretir; Claude bu dosyaya DOKUNMAZ
- `veri_sablonu.py` — veri dosyası şablonu; Claude bunu referans alır

---

## ⚡ ALTIN KURAL

**SUBAGENT / TASK KULLANMA. Her şey ana conversation'da, doğrudan Bash ile yapılır.**

| Yanlış ❌ | Doğru ✅ |
|-----------|---------|
| Her PDF için Task agent | 1 Bash: `python pdf_reader.py` |
| excel_generator.py'yi kopyala/düzenle | Write ile sadece veri.py yaz |
| 7 subagent → 40 dakika | 4 Bash → 4 dakika |

---

## AKIŞ — 6 ADIM

### Adım 1 — Klasörü tara (Bash)

```bash
ls "KLASOR_YOLU"
```

- RFQ: adında "RFQ", "Talep", "List", "Inquiry" geçen dosya (.docx / .pdf / .xlsx)
- Teklifler: PDF, Excel, Word (.docx) ve **Outlook MSG (.msg)** dosyaları
- MSG dosyası: tedarikçi teklifi mail gövdesine yazılmışsa `.msg` olarak kaydedilmiş olabilir
- Atla: görsel dosyalar (50KB altı), `desktop.ini`, `.DS_Store`

---

### Adım 2 — Tüm dosyaları oku (1 Bash komutu)

```bash
python3 "C:\Users\tugrademirors\.claude\skills\teklif mukayese\pdf_reader.py" "KLASOR_YOLU"
```

Çıktıyı **ana konuşmada** oku ve analiz et.

**Desteklenen formatlar (tek komutla okunur):**
- `.pdf` → pdfplumber (metin + tablolar)
- `.xlsx` / `.xls` → openpyxl
- `.docx` → python-docx (paragraf + tablolar)
- `.msg` → extract-msg (Kimden / Konu / Tarih / Gövde)

**MSG özel not:** Mail gövdesi hem tedarikçi cevabını hem de altta alıntılanan orijinal
RFQ'yu içerir. Tedarikçinin fiyatları üst kısımdadır; aşağıya doğru alıntı tekrar eder.

**Kütüphane eksikse:** Script uyarı verip o formatı atlar, diğerlerine devam eder.
```bash
python -m pip install extract-msg   # MSG için
pip install python-docx             # Word için
```

**Görsel PDF:** pdfplumber "Metin çıkarılamadı" uyarısı verirse → Read tool ile PDF'i
direkt aç (Claude multimodal görür). Subagent AÇMA. Bu durumda gözle okuma zaten
mecburidir; ama Adım 2b gereği **her teklifte** gözle doğrulama yapılır.

---

### Adım 2b — Gözle doğrula (ZORUNLU)

Metin çıkarımı başarılı olsa bile her tedarikçinin fiyat sayfasını Read tool ile aç
ve çıkarılan veriyle karşılaştır.

**Neden:** pdfplumber düz metin döndürür, kolon hizası kaybolur. Çok kolonlu bir fiyat
tablosunda bir kalemin fiyatı komşu satıra kayabilir ve bu **sessizce** olur — hiçbir
uyarı çıkmaz, çıktı düzgün görünür, mukayese tamamen yanlış olur. Çıkarımın çökmesi
tehlikeli değildir (gürültülüdür, fark edilir); tehlikeli olan başarılı görünüp yanlış
üretmesidir.

**Karşılaştır:** kalem sayısı, her birim fiyat, para birimi, toplam.

**Özellikle metin çıkarımının kaybettiklerini ara:**
- Üstü çizili eski fiyat, elle düzeltme, kaşe/imza ile eklenmiş not
- Dipnot: "KDV hariç", "10'lu set fiyatıdır", "nakliye hariç", "fiyatlar X gün geçerli"
- Sayfa arasında bölünmüş tablo — devam sayfasındaki kalemler atlanmış olabilir
- Toplamın altındaki indirim / iskonto satırı
- Adet kademesine göre değişen fiyat (100 adet üstü farklı birim fiyat)
- Aynı kalem için birden fazla marka/opsiyon fiyatı

**Tutarsızlık bulursan DUR ve kullanıcıya sor.** Hangi kaynağın doğru olduğuna sessizce
karar verme — PDF'te gördüğünü ve scriptin çıkardığını yan yana göster.

---

### Adım 3 — Veri çıkar (ana konuşmada)

Script çıktısından şunları çıkar:

**rfq_items** — RFQ dosyasından, sıra korunur:
```python
{"item": 1, "spec": "P/N 619501 Diaphragm...", "qty": 8, "unit": "EA"}
```

**suppliers** — Her tedarikçi için:
```python
{
    "name":      "KısaAd",         # sütun başlığı
    "full_name": "Tam Firma Adı",
    "color":     "D9E1F2",         # renk sırası aşağıda
    "currency":  "USD",
    "prices":    {1: 1530.10, 2: None, ...},  # None = N/A
    "delivery":  "6 to 8 Weeks",        # varsayilan teslim suresi
    # Opsiyonel — kalem bazli farkli teslim suresi varsa:
    # "delivery_times": {3: "Stokta", 7: "8-10 Hafta"},  # eksikler "delivery"'e duser
    # Opsiyonel — REMARKS sutunu (4. sutun): rulman markasi, firma ek bilgisi vb.
    # "remarks": "Tum kalemler SKF marka",        # varsayilan (tum fiyatli kalemler)
    # "remarks_times" yerine kalem bazli: "item_remarks":
    # "item_remarks": {1: "FAG NJ orijinal", 3: "SKF muadil"},  # eksikler "remarks"'e duser
    #   NOT: N/A (fiyat verilmeyen) kalemde SADECE item_remarks gosterilir; genel "remarks" yazilmaz.
    "payment":   "100% T/T Advance",
    "incoterm":  "EXW China",
    "location":  "China",
    # Opsiyonel — birden fazla kalemi tek set/kit olarak fiyatlayan tedarikçiler icin:
    # "kits": [
    #     {"items": [4, 5, 6], "label": "FSA, Torque Bar & Spring Kit 1250RNT300",
    #      "sets": 6, "unit_price": 12527.90, "total": 75167.40, "delivery": "120 Days",
    #      "remarks": "Komple set, Timken"},   # opsiyonel kit remarks
    # ],
    # Kit items: prices dict'te None olarak kalir; tabloda birlestirilmis hucre olarak gosterilir.
    # Grand Total: kit["total"] otomatik eklenir (hem Excel SUM formulu hem Python hesabi).
}
```

**Renk sırası:** `D9E1F2` → `E2EFDA` → `FFF2CC` → `FCE4D6` → `EAD1DC`

**Eşleştirme kuralı:**
1. P/N kodu varsa → direkt eşleştir
2. Yoksa → açıklama benzerliği %70+
3. Eşleşme yok veya fiyat `$ -` veya `NO QUOTE` → `None`

**REMARKS sütunu (4. sütun) — her tedarikçi için kalem bazında doldur:**
Teklifte geçen, fiyat/teslim dışındaki ilgili her ek bilgi buraya yazılır:
- **Rulman markası / muadil bilgisi** (örn. "SKF orijinal", "FAG muadil", "Timken")
- Teklife eklenen menşei, parti/lot, OEM/aftermarket ayrımı
- Garanti, sertifika, minimum sipariş, kısmi teslim gibi kaleme özel şart
- N/A kalemde firmanın belirttiği neden ("üretimden kalktı", "muadil önerildi")

Yazım: tüm kalemlere aynı bilgi (örn. tek marka) → `"remarks"`; kalem kalem farklı →
`"item_remarks": {1: "FAG", 3: "SKF muadil"}`. N/A kaleminde sadece `item_remarks` görünür.

**Anomali Tespiti — NOTLAR listesi için aktif ara:**

| Durum | NOTLAR'a ekle |
|-------|---------------|
| Supplier qty ≠ RFQ qty | `"⚠ FIRMA – Kalem N: X adet teklif verilmiş; RFQ miktarı (Y adet) esas alındı."` |
| RFQ dışı ekstra kalem | `"⚠ FIRMA – Kalem N (açıklama): RFQ dışı kalem, toplamdan çıkarıldı."` |
| Ambalaj/belge/nakliye ücreti | `"⚠ FIRMA – Ek ücret: açıklama ($XXX); Grand Total'a dahil edildi/edilmedi."` |
| Firma toplamı ≠ hesaplanan | `"⚠ FIRMA – Firma toplamı $X,XXX; hesaplanan $X,XXX. Hesaplanan değer kullanıldı."` |
| Fiyat geçerlilik şartı | `"ℹ FIRMA – Fiyatlar XX gün için geçerlidir."` |
| MOQ şartı | `"ℹ FIRMA – MOQ: N adet; RFQ miktarı altında."` |
| Para birimi farkı | **Yazma** — excel_generator.py otomatik ekler |

**AI_ANALIZ için yazılacaklar (liste — her madde ayrı satırda • ile gösterilir):**
- Fiyat aralığı ve fark %'si (en ucuz → en pahalı)
- Incoterm farkı: EXW tekliflerin nakliye maliyeti içermediğine dikkat çek
- Ödeme riski: 100% avans talep eden firmalar
- Teslimat süresi karşılaştırması
- N/A analizi: hangi firma kaç kalem atladı
- Genel tavsiye: fiyat–şart–süre dengesi

---

### Adım 4 — Kur verisi (HEDEF DAİMA USD)

> 🔒 **DEĞİŞMEZ KURAL:** Mukayese tablosu **HER ZAMAN tek para birimi = USD** bazlıdır.
> Hedef asla EUR / TL / GBP olamaz. Tüm yabancı para birimleri USD'ye çevrilir.
> **ASLA tahmin yapma, ASLA 1 EUR = 1 USD (1:1) kabul etme.** Kullanıcı kur vermese bile
> **DAİMA canlı kur çek.** Kullanıcı kur verirse onu kullan, vermezse otomatik çek.

Veri çıkardıktan sonra tekliflerde geçen TÜM para birimlerini topla (USD, EUR, TRY, GBP, …):

```
Tüm fiyatlar zaten USD mi?
  → EVET:  KUR = {"USD": 1.0},  KUR_TARIHI = "Tum teklifler USD"
  → HAYIR (USD dışında en az bir birim varsa — hepsi aynı yabancı birim olsa bile):
      DAİMA canlı kur çek:
      WebFetch → https://api.exchangerate-api.com/v4/latest/USD
      Dönen veri: 1 USD = X EUR, 1 USD = Y TRY, 1 USD = Z GBP ...
      KUR dict "1 birim yabancı = kaç USD" formatındadır → değerleri TERS çevir:
        KUR["EUR"] = 1 / X   (örn. 1 USD = 0.92 EUR → 1/0.92 = 1.0870)
        KUR["TRY"] = 1 / Y
        KUR["GBP"] = 1 / Z
      KUR["USD"] = 1.0 her zaman eklenir.
      KUR_TARIHI = bugünün tarihi (GG.AA.YYYY)
```

**Kur çekilemezse DUR** — kullanıcıdan iste, ASLA tahmin etme, ASLA 1:1 kullanma.

**Kullanıcı kur verirse:** Verilen kuru kullan (örn. "1 EUR = 1.15 USD" → KUR["EUR"] = 1.15),
ama diğer eksik birimleri yine canlı çek. Hedef yine USD.

---

### Adım 5 — Excel üret (Write + 1 Bash)

**ESKI YÖNTEM ❌:** excel_generator.py'yi kopyalayıp temp dosyaya yaz (500 satır)

**YENİ YÖNTEM ✅:** Sadece veri.py dosyasını proje klasörüne yaz (~40 satır)

```
1. Write tool → "KLASOR_YOLU/veri.py" (bkz. veri_sablonu.py şablonu)
2. Bash ile çalıştır:
   python "C:\Users\tugrademirors\.claude\skills\teklif mukayese\excel_generator.py" "KLASOR_YOLU/veri.py"
3. Excel otomatik oluşur
4. __pycache__ klasörünü sil — veri.py'yi SILME (proje verisi, yeni teklif gelince güncellenir)
```

**Yeni teklif geldiğinde:** veri.py'yi yeniden yazmak yerine `suppliers` listesine yeni blok ekle → generator'ı tekrar çalıştır → Excel otomatik genişler.

**CIKTI yolu yazarken dikkat:** Python string içinde Türkçe karakter varsa
unicode escape kullan: `ü` → `\u00fc`, `ş` → `\u015f`, `ğ` → `\u011f`
Örnek: `"C:/Users/.../Masa\u00fcst\u00fc/..."`

**veri.py içeriği** (sadece değişkenler, hiç logic yok):
```python
CIKTI      = "C:/Proje/Mukayese_20260222.xlsx"
KUR_TARIHI = "22.02.2026"
RFQ_ADI    = "Safa Clutch Talep 1"
KUR        = {"USD": 1.0}
rfq_items  = [
    {"item": 1, "spec": "...", "qty": 4, "unit": "EA"},
    ...
]
suppliers  = [
    {"name": "ADT", "full_name": "...", "color": "D9E1F2", ...},
    ...
]

# Opsiyonel — yoksa Excel'de bu bloklar basılmaz
NOTLAR = [
    "⚠ FIRMA – Kalem N: açıklama...",
    "ℹ FIRMA – Bilgi notu...",
]
AI_ANALIZ = [
    "Fiyat aralığı: $X,XXX (FirmaA) → $X,XXX (FirmaB), fark %XX.",
    "EXW teklifler nakliye içermiyor; bu fark gözetilmeli.",
    "Ödeme riski: FirmaX 100% avans talep ediyor.",
    "Teslimat: FirmaB en hızlı (X iş günü); FirmaC en uzun (X hafta).",
    "Tavsiye: FirmaY fiyat-şart-süre dengesi açısından öne çıkıyor.",
]
```

---

## ÇIKTI YAPISI

```
Satır 1  │ [GYP + RFQ Adı]  │ Firma1 ─────── │ Firma2 ─────── │ ...
Satır 2  │ Item│Spec│Qty│Unit│ Birim(USD)│Toplam(USD)│Teslim│Remarks│ ...
─────────┤─────────────────────────────────────────────────
Satır 3+ │ veri satırları (N/A gri, min yeşil, max kırmızı)
...      │
GT satır │ GRAND TOTAL (USD)  │ ──│──│SUM│──  │ ...  lacivert
GT+1     │ Payment Terms       │ her tedarikçi için    │ ...  koyu gri
GT+2     │ Incoterm            │                       │
GT+3     │ Delivery Location   │                       │
GT+5     │ [dipnot — kur tarihi]
         │  (boş satır)
GT+7     │ ANOMALILER & NOTLAR [turuncu başlık]  (NOTLAR varsa)
GT+8..n  │   ⚠ / ℹ  her not — ayrı satır, sarı arka plan, sınır yok
         │  (boş satır)
GT+n+2   │ YAPAY ZEKA ANALIZI  [mavi başlık]     (AI_ANALIZ varsa)
GT+n+3   │   analiz metni — wrap, açık mavi arka plan, sınır yok
```

**3 Sheet:** Mukayese | Kur Bilgisi | Ham Veri

**Renk referansı:**

| Öğe | Hex |
|-----|-----|
| Başlık | `#1F3864` |
| Min birim fiyat (yeşil) | `#C6EFCE` |
| Max birim fiyat (kırmızı) | `#FFC7CE` |
| N/A | `#D3D3D3` |
| Grand Total / Ticari bilgi | `#1F3864` / `#2F4F4F` |

**Border (otomatik):**

| Çizgi | Kalınlık |
|-------|---------|
| Dış çerçeve | thick |
| Satır 1/2 altı, D sütunu sağı, tedarikçi ayırıcı, GT üstü | medium |
| Veri hücreleri | thin |

---

## ÖZET (işlem sonunda chat'e yaz)

```
İşlem Tamamlandı
────────────────────────────────────────
Tedarikçi    : N
İşlenen kalem: N
N/A kalem    : Firma:sayı | ...
Kur tarihi   : GG.AA.YYYY  (veya "Tüm teklifler USD")

En düşük     : FirmaX — $XXX,XXX
En yüksek    : FirmaY — $XXX,XXX
────────────────────────────────────────
Dosya: Mukayese_TARIH.xlsx
⚠ [varsa uyarılar]
```

---

## ALTERNATİF TEKLİF (Aynı Firmadan İkinci Opsiyon)

Kullanıcı "alternatif teklif", "ikinci opsiyon", "aynı firmadan farklı teklif" derse
veya dosya adında "Alt", "Alternatif", "Alternative", "Option" geçiyorsa → bu akışı uygula.

**Revizeden farkı:** Mevcut sütunu güncellemez — yanına YENİ sütun olarak ekler.

### Kurallar

| Alan | Kural |
|------|-------|
| `name` | `FirmaAdi-Alt` (örn. `ADT-Alt`) |
| `full_name` | `Firma Adı (Alternatif / Quote#)` |
| `color` | Ana firmayla görsel bağ için benzer ton — standart 5 renkten bağımsız seç (örn. ADT mavi `D9E1F2` → Alt için `BDD7EE`) |
| Konum | `suppliers` listesinde orijinal firmanın hemen arkasına ekle |
| NOTLAR | Fiyat farklılıkları, kapsam farkı, teslimat farkı zorunlu olarak belgelenir |

### Renk önerileri (ana renge göre)
| Ana renk | Alternatif tonu |
|----------|-----------------|
| `D9E1F2` (mavi) | `BDD7EE` |
| `E2EFDA` (yeşil) | `C6E0B4` |
| `FFF2CC` (sarı) | `FFE699` |
| `FCE4D6` (turuncu) | `F4B183` |
| `EAD1DC` (pembe) | `D9A6BA` |

### NOTLAR'a zorunlu eklenecekler
```
"ℹ FirmaAdi-Alt – Aynı firmadan alternatif teklif; orijinal sütunun yanında gösterilmiştir."
"⚠ FirmaAdi-Alt – Kalem N: $X (Alt) vs $Y (orijinal), fark %Z. [açıklama / doğrulama gerekli]"
```

---

## REVİZE TEKLİF AKIŞI

Kullanıcı "güncelle", "revize geldi", "teklifi değişti" gibi bir ifade kullanırsa
veya klasörde adında "Rev", "Revize", "Revised", "v2", "güncel", "update" geçen
yeni bir dosya varsa → bu akışı uygula.

### Adımlar

1. **Revize dosyayı oku** — pdf_reader.py ile veya Read tool ile
2. **Tedarikçiyi tespit et** — dosya adı veya içerik → veri.py'deki `name`/`full_name` ile eşleştir
3. **Eşleşme kararı:**

| Durum | Eylem |
|-------|-------|
| veri.py'de aynı firma var | Mevcut bloğu güncelle — YENİ FIRMA EKLEME |
| veri.py'de bu firma yok | Normal akış — yeni supplier olarak ekle |
| Emin değilsen | Kullanıcıya sor: "Bu X firmasının revizyonu mu, yoksa yeni firma mı?" |

4. **veri.py'de değişen alanları güncelle:**
   - `prices`: sadece değişen kalemleri güncelle, değişmeyenlere dokunma
   - `delivery`, `delivery_times`, `payment`, `incoterm`: değiştiyse güncelle
   - `currency`: değiştiyse güncelle

5. **NOTLAR'a revizyon notu ekle** (başa, diğer notların üstüne):
   ```
   "ℹ FİRMA – Teklif GG.AA.YYYY tarihinde revize edildi. "
   "Değişen kalemler: Kalem N: ESKİ → YENİ EUR, Kalem M: ESKİ → YENİ EUR."
   ```

6. **AI_ANALIZ'i güncelle** — revizyon fiyat sıralamasını değiştiriyorsa yeniden yaz

7. **Excel'i yeniden üret** → `__pycache__` sil, veri.py koru

### Revizyon notu örneği
```python
NOTLAR = [
    "ℹ Göver – Teklif 25.02.2026 tarihinde revize edildi. Kalem 3: 75 EUR → 65 EUR, Kalem 5: 122 EUR → 110 EUR.",
    # ... önceki notlar
]
```

---

## ÖZEL DURUMLAR

**Para birimi dönüşümü:** `currency: "EUR"` yaz → script otomatik USD'ye dönüştürür.
Hedef DAİMA USD'dir (bkz. Adım 4).

**Firma içi KARIŞIK para birimi (kalem bazında farklı birim):** Bazı tedarikçiler aynı
teklifte kalem kalem farklı para birimi kullanır (örn. fallarrester USD, göz duşu EUR,
gözlük TL, el feneri GBP). Bu durumda `currency` varsayılan birimi belirtir, istisna
kalemler `item_currency` ile override edilir — **manuel USD'ye çevirmeye GEREK YOK,
script kalem bazında çevirir:**
```python
{
    "name": "Guclu", "currency": "EUR",          # varsayilan birim
    "item_currency": {10: "TRY", 15: "GBP", 16: "USD"},  # istisna kalemler
    "prices": {4: 830.0, 10: 380.0, 15: 31.5, 16: 1.0, ...},  # her biri kendi biriminde
}
```
`KUR` dict'inde geçen tüm birimler (EUR, TRY, GBP, …) bulunmalı (Adım 4'te canlı çekilir).
Otomatik "Anomaliler & Notlar" satırı firmanın tüm orijinal birimlerini listeler.

**Ekstra ücretler:** Tedarikçi belge/nakliye/ambalaj ücreti eklemişse supplier bloğuna
`extra_costs` ekle → generator otomatik olarak Grand Total'dan ÖNCE tek bir "Ek Ucretler"
satırı basar (Toplam sütununda tutar, Remarks sütununda amaç), tutarı Grand Total'a dahil eder.
```python
"extra_costs": [
    {"label": "Ambalaj ucreti", "amount": 500.0},                  # supplier currency
    {"label": "Navlun+Sigorta", "amount": 1787.0, "currency": "USD"},
],
```
Arka plan `#FFF2CC`, italik. Birden fazla ücret aynı satırda toplanır, etiketler `;` ile birleşir.

**Matematik kontrolü:** Tedarikçi kendi toplamını yazmışsa `birim × qty` ile karşılaştır.
Fark varsa özette uyar, tabloda hesaplanan değeri kullan.

**Tedarikçi qty ≠ RFQ qty:** Tedarikçi farklı adet üzerinden teklif vermişse birim fiyatı
doğrula, RFQ miktarını esas al, özette uyar.

---

## SKILL OTOMATİK GÜNCELLEME KURALI

Her execution sonunda şu soruyu sor:

> "Bu mukayesede mevcut skill yapısıyla karşılanamayan, gerçekten yeni bir mimari durum var mıydı?"

### Güncelleme GEREKTİREN durumlar (yeni mimari pattern)
- Mevcut `suppliers` / `rfq_items` yapısıyla ifade edilemeyen yeni bir alan türü
  (örn. miktar bazlı kademeli fiyat, koşullu indirim, çoklu lot)
- pdf_reader.py'nin çözemediği yeni bir input formatı
- excel_generator.py'ye yeni bir davranış eklenmesini gerektiren çıktı ihtiyacı
- Daha önce hiç karşılaşılmamış ve tekrar karşılaşılabilecek bir anomali tipi

### Güncelleme GEREKTİRMEYEN durumlar (normal varyasyon)
- Farklı fiyat, para birimi, firma sayısı, kalem sayısı
- Farklı teslim süreleri, ödeme koşulları, incoterm
- delivery_times, NOTLAR, AI_ANALIZ içeriği — bunlar zaten esnektir
- Firma adı, lokasyon, renk farklılıkları

### Güncelleme Akışı
1. Yeni pattern tespit et
2. **Önce kullanıcıya sor:** "X durumu yeni bir pattern, skill.md'ye şunu eklemek istiyorum: [özet]. Onaylıyor musun?"
3. Onay alınınca → skill.md ve gerekirse veri_sablonu.py güncelle
4. `excel_generator.py`'e dokunmak gerekiyorsa → ayrıca onay al, mevcut formatı bozma
5. GitHub'a push et

---

## GÜVENLİK
- Orijinal dosyalara dokunma
- Kur çekilemezse dur, tahmin yapma
- `$ -` veya boş fiyat veya `NO QUOTE` → `None`

---

## VAULT ENTEGRASYONU

**İlgili Topic:** `Topics/Satin-Alma-Otomasyonu.md`

Skill tamamlandıktan sonra session kaydet:

```bash
PYTHONUTF8=1 python ~/.claude/skills/session-memory/scripts/obsidian_writer.py save \
  --project "Satin-Alma-Otomasyonu" \
  --title "Teklif mukayese: <RFQ adı kısa>" \
  --summary "<N> tedarikçi karşılaştırıldı. En düşük: <firma> (<tutar>). En yüksek: <firma> (<tutar>). Excel oluşturuldu." \
  --done "Teklifler okundu|Veri çıkarıldı|Excel oluşturuldu" \
  --tags "teklif-mukayese,satinalma,excel"
```

---

## TEKNİK NOT — MergedCell Border Kısıtlaması

openpyxl, non-topleft MergedCell hücrelerine border yazmıyor (kaydetmiyor).
**Çözüm (excel_generator.py'de uygulandı):** Her section'ın son sütunu merge'e dahil
edilmez; regular cell olarak bırakılır, aynı fill rengi verilir. Böylece thick/medium
borderlar tüm tabloda tutarlı görünür.
