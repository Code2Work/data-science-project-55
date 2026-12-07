# Data Science Project 55 — TatlıDükkanı Bütçe Takibi (Excel)

**Modül**: Power BI (Module 301), Excel Dashboard ünitesi • **Süre**: 2-3 saat
**Dersler**: Excel Dashboard Part 1–6 sonrası. Gereken her adım derste Pazarcım verisiyle yapıldı; burada aynı adımları başka bir soruya uygulayacaksın.

---

## 🎯 Proje Senaryosu

DS-25'teki **TatlıDükkanı**'nı hatırla: İstanbul'da 5 şube. 2025 başında her şubeye aylık ciro hedefi konmuştu. Yıl bitti.

Yöneticin Power BI lisansı olmayan yönetim kuruluna **tek bir Excel dosyası** göndermek istiyor. Sorusu tek: **Hangi şube hedefini tuttu, hangisi geride kaldı?**

---

## 📊 Veri Setleri

`veri-setleri/` klasöründe 2 CSV var:

| Dosya | Satır | Açıklama |
|-------|-------|----------|
| `tatlidukkani_2025.csv` | 365 | 2025 yılı tüm satışlar (DS-25'teki dosyanın aynısı) |
| `butce_2025.csv` | 60 | 5 şube × 12 ay ciro hedefi |

**Sütunlar**:
```
tatlidukkani_2025.csv: Tarih, Sube, Musteri_ID, Urun_Kategorisi, Urun_Adi,
                       Miktar, Birim_Fiyat, Toplam_Tutar, Musteri_Tipi, Odeme_Yontemi
butce_2025.csv:        Sube, Ay (2025-01 … 2025-12), Butce_TL
```

---

## 📦 Proje Kurulumu

```bash
git clone <your-fork-url>
cd data-science-project-55
```

> ### ⚠️ ÖNEMLİ — CSV'ye çift tıklama (bunu atlarsan bütün sayılar yanlış çıkar)
>
> CSV'deki fiyatlar **nokta ondalıklı**: `71.83` = 71 lira 83 kuruş. Türkçe Excel noktayı *binlik ayraç* sanar, `71.83` **`7183`** olur.
> Part 1'deki yolu izle:
>
> 1. Boş bir çalışma kitabı aç → **Veri > Veri Al > Metin/CSV** (Windows: **Veri > Metinden/CSV'den**) → dosyayı seç.
> 2. Önizlemede **Veri dönüştürme**'ye bas. Power Query açılır.
> 3. Sağdaki **Uygulanan Adımlar**'da otomatik **Değiştirilen sütun türü** adımını sil.
> 4. `Birim_Fiyat` ve `Toplam_Tutar` sütunlarını seç → sağ tık → **Değişiklik türü > Yerel ayar kullanılıyor…** →
>    Ondalık Sayı, **İngilizce (Amerika Birleşik Devletleri)**. `Tarih` → Tarih, `Miktar` → Tüm Sayı.
> 5. **Kapat ve Yükle**. Veri yeni bir sayfaya **Tablo** olarak iner.
>
> Aynısını `butce_2025.csv` için yap (`Butce_TL` → Tüm Sayı, `Ay` metin kalsın).
>
> **Kontrol:** 2025 toplam ciro **174.703,91 TL**, ortalama sipariş **478,64 TL**, bütçelerin toplamı **174.250 TL** çıkmalı.
> Milyonlar görüyorsan 3. ya da 4. adımı atlamışsın demektir.

Masaüstü Excel kullan (Microsoft 365, Windows ya da Mac). Excel web'de dilimleyici ve zaman çizelgesi kısıtlı, Google Sheets'ten indirilen dosyada dilimleyici gelmez.

---

## 📋 Görevler

### 1. Tablolara ad ver
Satış tablosunun adı `Satislar`, bütçe tablosunun adı `Butce` olsun (**Tablo** sekmesi, Windows'ta **Tablo Tasarımı** > sol üstteki Tablo Adı).

### 2. Ay sütunu (Part 2)
`Satislar` tablosuna `Ay` sütunu ekle. Değeri `2025-01` biçiminde olmalı ki bütçedeki `Ay` ile eşleşsin: **METNEÇEVİR** kullan.
Türkçe Excel'de ay kodu `aa`, yıl kodu `yyyy`.

### 3. Gerçekleşen ve sapma (Part 3)
`Butce` tablosuna iki sütun ekle:
- `Gerceklesen_TL`: o şubenin o ayki cirosu. `Satislar`'dan **ÇOKETOPLA** ile, iki koşulla (şube ve ay).
- `Sapma_%`: (gerçekleşen − bütçe) / bütçe. Yüzde biçimiyle göster.

### 4. Pivot ve grafik (Part 4–5)
- En az **2 pivot**. Örnek: şube başına bütçe ve gerçekleşen (`Butce`'den), aylık ciro (`Satislar`'dan).
- Ciro **Topla** ile hesaplanmalı. Başlıkta "Say" görüyorsan alan sayılıyordur, düzelt.
- En az **1 PivotChart**.

### 5. Etkileşim (Part 5)
- Bir **Şube dilimleyicisi** ekle.
- **Rapor Bağlantıları** ile en az 2 pivota bağla. Bir pivot listede görünmüyorsa başka bir kaynaktan kurulmuştur: aynı Tablo'dan kurulan pivotlar birlikte süzülür.
- *(Öneri)* `Tarih` için zaman çizelgesi.

### 6. Panel sayfası (Part 6)
Ayrı bir `Panel` sayfası kur:
- **3 KPI**: Toplam Ciro, Ortalama Sipariş, Bütçe Gerçekleşme % (toplam gerçekleşen / toplam bütçe)
- `Sapma_%`'ta **koşullu biçimlendirme**: hedefin altı (sıfırdan küçük) kırmızı
- Grafikler ve dilimleyici
- **1-2 cümlelik yorum** (metin kutusu ya da hücre): hangi şube hedefin altında kaldı, neden olabilir?

---

## 📤 Submission — Pumble'dan .xlsx ve Ekran Görüntüsü Gönder

1. Dosyayı **.xlsx** olarak kaydet (CSV değil; pivotlar ve dilimleyici yalnız .xlsx'te kalır).
2. **Panel sayfasının ekran görüntüsünü al** (tam ekran).
3. **Pumble'dan Burak Alparslan'a özel mesaj (DM) olarak `.xlsx` dosyanla birlikte gönder.** Formüller ve dilimleyici bağlantıları ekran görüntüsünde görünmüyor, dosya şart.
4. Mesaj formatı:
   ```
   DS-55 Submission
   Repo: <senin GitHub fork URL'in>
   Ek: tatlidukkani-butce.xlsx, panel.png
   ```
5. Eğitmen kontrol edip "geçti" işaretler — Kaizu'da skor 100 görünür.

---

## ✅ Başarı Kriterleri

**Geçmek için şart:**
- [ ] Sayılar doğru: toplam ciro 174.703,91 TL, ortalama sipariş 478,64 TL (bkz. Proje Kurulumu)
- [ ] Veri Excel Tablosu olarak; `Ay` sütunu METNEÇEVİR ile
- [ ] `Gerceklesen_TL` formülle (ÇOKETOPLA iki koşullu; ÇAPRAZARA ile kurulan eşleşme de kabul), `Sapma_%` hesaplı
- [ ] En az 2 pivot (ciro Topla ile) ve en az 1 PivotChart
- [ ] Şube dilimleyicisi en az 2 pivota bağlı
- [ ] Ayrı Panel sayfası: 3 KPI, sapmada koşullu biçimlendirme, 1-2 cümle yorum

**Öneri** (geçmeyi etkilemez):
- [ ] Zaman çizelgesi
- [ ] KPI'lar pivottan ÖZETVERİAL ile (dilimleyiciyle birlikte değişsin)
- [ ] Kılavuz çizgileri kapalı, panel tek ekrana sığıyor
- [ ] Hedef altı şube grafikte de ayırt ediliyor

---

## 💡 İpuçları

- **Tablo içinde satır başvurusu:** `=` yaz, sonra aynı satırdaki hücreye tıkla; Excel `[@Sube]` gibi yazar. Mac Türkçe Excel'de elle yazılan bazı kısa biçimler hata verebiliyor.
- **İki koşullu toplam:** `=ÇOKETOPLA(toplanacak; koşul_sütunu1; koşul1; koşul_sütunu2; koşul2)` — toplanacak sütun **ilk** sırada.
- **Formül ayracı:** Excel'in `;` istiyorsa `;`, `,` istiyorsa `,`. İngilizce kaynaktan kopyalanan formülde ad da farklıdır (`SUMIFS` = `ÇOKETOPLA`, `TEXT` = `METNEÇEVİR`).
- **ÇAPRAZARA `#YOK` veriyorsa:** iki hücrede boşluk ya da metin-sayı farkı olabilir. `=A2=B2` ile kontrol et, hatayı EĞERHATA ile gizleme.
- **Formül KPI'ları dilimleyiciyi duymaz.** Dilimleyiciyle değişsin istiyorsan KPI'ı pivottan al: `=` yaz, pivot hücresine tıkla.

---

## 🚫 Dikkat

- `veri-setleri/` içindeki CSV'leri değiştirme. Yeni veri gelirse CSV'ye eklenir, tabloya elle satır yazılmaz.
- `.xlsx` dosyasını commit etmene gerek yok, Pumble'dan gönder.
