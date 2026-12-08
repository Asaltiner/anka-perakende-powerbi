# Anka Perakende – Power BI Satış Analizi

Hayali bir perakende zinciri olan **Anka Perakende A.Ş.**'nin 8 şubesine ait 2024–2025 satış verisi üzerinde uçtan uca bir Power BI projesi.
SSIS veya SQL veri ambarı kullanmadan; **ETL, veri temizleme, tekilleştirme, star schema modelleme, DAX ve dashboard** adımlarının tamamı Power BI Desktop içinde (Power Query + DAX) yapılmıştır.

> Veri seti gerçek değildir; gerçek hayattaki veri sorunlarını taklit etmek için **bilinçli olarak kirletilmiş** şekilde üretilmiştir.

![Yönetici Özeti](docs/images/01-yonetici-ozeti.png)

---

## İçindekiler
- [Veri Kaynakları](#veri-kaynakları)
- [Veri Sorunları ve Çözümleri](#veri-sorunları-ve-çözümleri)
- [Veri Modeli](#veri-modeli)
- [DAX Ölçüleri](#dax-ölçüleri)
- [Dashboard](#dashboard)
- [Bulgular](#bulgular)
- [Öneriler](#öneriler)
- [Projeyi Çalıştırma](#projeyi-çalıştırma)

---

## Veri Kaynakları

| Dosya | İçerik |
|---|---|
| `data/raw/Satislar/*.xlsx` | 24 aylık satış dosyası (2024: "Satislar" sayfası, 2025: farklı formatta "Rapor" sayfası) |
| `data/raw/Subeler.xlsx` | 8 şube bilgisi |
| `data/raw/Urunler.xlsx` | Ürün kataloğu, liste fiyatı, birim maliyet |
| `data/raw/Musteriler.xlsx` | 1.945 müşteri kaydı |
| `data/raw/Hedefler.xlsx` | Şube bazında aylık satış hedefleri (geniş/pivot formatta) |

Kaynak klasör yolu `KlasorYolu` parametresi ile yönetilir; proje başka bir bilgisayarda tek parametre değiştirilerek çalıştırılabilir.

---

## Veri Sorunları ve Çözümleri

| Tablo | Sorun | Çözüm (Power Query) | Etki |
|---|---|---|---|
| Satış klasörü | Klasörde "Kopya" dosyalar | `Folder.Files` + dosya adı filtresi | 24 dosya |
| FactSatis_2025 | Rapor formatı: üstte 3 başlık satırı, farklı sütun adları | `Table.Skip(…, 3)` + `PromoteHeaders`, sütun adları 2024 ile eşlendi | — |
| FactSatis_2025 | TOPLAM ve boş satırlar | Fatura No `FTR-` / `IAD-` ile başlar filtresi | 24 satır silindi |
| FactSatis | Şube kodlarında boşluk, küçük harf, `İ` | Kırp + BÜYÜK HARF + `İ→I` | 8 temiz şube kodu |
| FactSatis | Ödeme türü yazım farkları | Değerleri değiştir | 2024: 9→4, 2025: 8→4 |
| FactSatis | Mükerrer satırlar | Yinelenenleri kaldır | 2024: 354, 2025: 412 satır |
| FactSatis | İndirim yüzde/oran karışık | `/100` dönüşümü | — |
| FactSatis | Boş / `-` müşteri kodu | `ANONIM` olarak işaretlendi | — |
| FactSatis_2025 | Tarih ve fiyat metin olarak (tr-TR) | Kültür bilgisiyle tür dönüştürme | — |
| DimUrun | Tekrarlayan ürün kodları, hatalı kategori adları | Tekilleştirme, kategori düzeltme | — |
| DimUrun | Eksik birim maliyet | `Liste Fiyatı × 0,6` tahmini + **Maliyet Tahmini mi** bayrağı | — |
| DimMusteri | Aynı kişi farklı kodlarla kayıtlı | Telefon normalizasyonu (`Text.Select` ile sadece rakam, son 10 hane) → grupla → asıl kod = en küçük kod | **1.945 kayıt → 1.800 tekil müşteri** |
| DimMusteri | Cinsiyet: E / K / Kadın / boş | Erkek / Kadın / Belirtilmemiş | — |
| DimMusteri | Doğum tarihi 31.12.1899 | Excel 1900 artık yıl hatası → `null` | — |
| DimMusteri | Ad/şehir büyük-küçük harf, çift boşluk | Her Sözcüğü Büyük (tr kültürü), Kırp/Temizle | — |
| FactHedef | Aylar sütunlarda (geniş format) | Unpivot | 184 satır |

**Önemli teknik notlar**
- Mükerrer müşteriler birleştirilirken fact tablosuna `KodEslesme` (eski kod → asıl kod) eşleme tablosu ile bağlandı; birleştirme öncesi/sonrası satır sayısı kontrol edildi (**39.371 = 39.371**, çoğalma yok).
- Power Query'de *sırala → yinelenenleri kaldır* her zaman sıralamayı korumaz; `Table.Buffer(Table.Sort(...))` ile doğru kaydın (dolu e-postalı) kalması garanti edildi.

Sonuç: **39.371 temiz satış satırı** (2024: 18.016, 2025: 21.355), hata oranı %0.

---

## Veri Modeli

Star schema; tüm ilişkiler **çoktan bire (*:1), tek yönlü**.

![Veri Modeli](docs/images/05-model.png)

| Fact | Boyutlar |
|---|---|
| FactSatis | DimTarih, DimSube, DimUrun, DimMusteri |
| FactHedef | DimTarih, DimSube |

- **DimTarih**: DAX ile (`CALENDAR`) üretildi, tarih tablosu olarak işaretlendi; Türkçe ay/gün adları ve doğru sıralama.
- Otomatik tarih/saat kapatıldı.
- Tüm ölçüler ayrı bir `_Olcumler` tablosunda.

---

## DAX Ölçüleri

| Ölçü | Açıklama |
|---|---|
| Net Ciro | `SUMX(FactSatis, ABS(Adet) × Birim Fiyat × (1 − İndirim) × iade işareti)` |
| Brüt Satış / İade Tutarı | İade hariç satış ve iadelerin tutarı |
| Maliyet / Brüt Kâr / Kâr Marjı % | Ürün maliyeti `RELATED` ile |
| Fatura Sayısı / Sepet Ortalaması | İade hariç `DISTINCTCOUNT` |
| İade Oranı % | İade tutarı / brüt satış |
| Müşteri Sayısı | ANONIM hariç tekil müşteri |
| Hedef / Hedef Gerçekleşme % | FactHedef ile |
| Net Ciro GY / Büyüme % | `SAMEPERIODLASTYEAR`; toplam satırda yanıltıcı sonuç vermemesi için `HASONEVALUE(Yıl)` kontrolü |

```dax
Büyüme % =
IF (
    HASONEVALUE ( DimTarih[Yıl] ),
    DIVIDE ( [Net Ciro] - [Net Ciro GY], [Net Ciro GY] )
)
```

---

## Dashboard

| Sayfa | İçerik |
|---|---|
| **Yönetici Özeti** | KPI kartları, aylık Net Ciro & Hedef trendi, şubelere göre ciro |
| **Şube Performansı** | Şube karşılaştırma tablosu (koşullu biçimlendirme), şube trendleri, hedef gerçekleşme sıralaması |
| **Ürün & Kategori** | Kategori cirosu, Ay × Kategori ısı haritası (mevsimsellik), en çok satan 10 ürün |
| **Müşteri** | Müşteri / fatura / sepet KPI'ları, cinsiyet dağılımı, şehir dağılımı, en değerli 10 müşteri |

![Şube Performansı](docs/images/02-sube-performansi.png)
![Ürün & Kategori](docs/images/03-urun-kategori.png)
![Müşteri](docs/images/04-musteri.png)

---

## Bulgular

| | 2024 | 2025 |
|---|---|---|
| Net Ciro | ₺12,33 M | ₺17,81 M (**+%44,5**) |
| Hedef | ₺12,78 M | ₺19,27 M |
| Hedef Gerçekleşme | %96,5 | **%92,5** |
| Sepet Ortalaması | ₺1.150 | ₺1.393 (+%21) |
| İade Oranı | %2,5 | %2,5 |

1. **Ankara Kızılay (ANK01) alarm veriyor.** 2025 Haziran'dan itibaren cirosu belirgin şekilde düşüyor; 2025 hedef gerçekleşmesi **%72** ile tüm şubelerin çok altında (diğerleri ~%94–98). Hedefler bu düşüşü öngörmemiş.
2. **Şirket hedefi kaçırdı ama büyüme güçlü.** +%44,5 büyümeye rağmen 2025 hedefinin %92,5'i tutturuldu; açığın büyük kısmı Ankara Kızılay kaynaklı.
3. **Büyümenin önemli kısmı fiyat kaynaklı.** Sepet ortalamasındaki ~%21 artış, 2025'teki ~%22'lik fiyat artışıyla uyumlu; hacim büyümesi daha sınırlı.
4. **İstanbul Ataşehir (IST03)** Eylül 2024'te açıldı; bu yüzden 2025 büyümesi %500'ün üzerinde görünüyor (yeni şube etkisi, karşılaştırılabilir değil).
5. **Belirgin mevsimsellik:** Kırtasiye Ağustos–Eylül'de (okul dönemi), Elektronik Kasım–Aralık'ta zirve yapıyor; Kasım kampanyası yılın en güçlü aylarından birini yaratıyor. Antalya şubesi yaz aylarında güçlü.
6. **Ciro ≠ kâr:** Elektronik en yüksek ciroyu getiren kategori ama marjı düşük (~%7–17); Kozmetik ürünlerinde marj %35–55.
7. **Kimliksiz satışlar yüksek:** İki yıllık cironun ~₺3,8 M'i (~%12–13) müşteri kodu olmayan (ANONIM) satışlardan geliyor.

---

## Öneriler

- **Ankara Kızılay** için kök neden analizi (rakip açılışı, personel, stok, lokasyon) yapılmalı; 2026 hedefleri gerçekleşen eğilime göre revize edilmeli.
- Hedef belirlemede **fiyat artışı ve mevsimsellik** ayrı ayrı hesaba katılmalı; yeni şubeler için ayrı bir "rampa" hedef modeli kullanılmalı.
- Kırtasiye ve Elektronik için stok ve kampanya planı **mevsimsel zirvelere** göre yapılmalı.
- Elektronikte ciroyu korurken marjı artırmak için **aksesuar / yüksek marjlı ürün çapraz satışı** denenmeli.
- Anonim satış oranını düşürmek için **sadakat programı / kasada telefon numarası** uygulaması başlatılmalı; bu, müşteri analizlerinin (RFM vb.) kapsamını genişletir.
- Kaynak sistemde **müşteri kaydı sırasında telefon tekilliği** kontrolü eklenmeli (mükerrer müşteri sorununu kaynağında çözer).

---

## Projeyi Çalıştırma

1. Repoyu klonlayın.
2. `powerbi/AnkaPerakende.pbip` dosyasını Power BI Desktop ile açın.
3. **Giriş > Verileri dönüştür > Parametreleri düzenle** ile `KlasorYolu` parametresini kendi `data\raw\` klasörünüzün yoluna ayarlayın (sonunda `\` olmalı).
4. **Yenile**.

**Araçlar:** Power BI Desktop (Power Query M, DAX), PBIP formatı, Git/GitHub
