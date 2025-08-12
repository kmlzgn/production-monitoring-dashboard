# Üretim Takip Paneli

Bu proje, Excel dosyasından üretim verilerini okuyarak filtrelenebilir ve görselleştirilebilir bir dashboard sunar. Kullanıcılar hat, operasyon, makine ve vardiya bazında çoklu filtreleme yapabilir, KPI göstergelerini ve haftalık üretim grafiklerini inceleyebilir. Panelde Türkçe/İngilizce dil desteği ve light/dark tema seçeneği mevcuttur.

## Özellikler

- **Excel'den veri okuma:** `UretimVerisi.xlsx` dosyasından veriler alınır.
- **Çoklu filtreleme:** Hat, operasyon, makine ve vardiya için dinamik ve çoklu seçimli filtreler.
- **KPI göstergeleri:** Üretim performansı, hurda oranı, duruş süresi gauge'ları.
- **Grafikler:** Haftalık üretim (line chart) ve vardiya bazlı üretim (stacked bar chart).
- **Çift dil desteği:** Türkçe ve İngilizce arası anında geçiş.
- **Tema seçimi:** Light ve dark mode, Bootstrap Icons ile modern tema butonu.
- **Responsive tasarım:** Tüm cihazlarda uyumlu ve mobilde optimize.

## Kurulum

1. Proje dosyalarını bir klasöre çıkarın.
2. `UretimVerisi.xlsx` dosyasını proje kök dizinine ekleyin.
3. Gerekli kütüphaneler CDN ile otomatik yüklenir:
   - [Chart.js](https://www.chartjs.org/)
   - [SheetJS](https://sheetjs.com/)
   - [Bootstrap Icons](https://icons.getbootstrap.com/)
4. `index.html` dosyasını tarayıcıda açın.

## Kullanım

- **Filtreleme:** Filtre kutusundan bir veya birden fazla değer seçin, "Filtrele" butonuna tıklayın.
- **Dil değiştirme:** Sağ üstteki EN/TR butonları ile anında dil değiştirin.
- **Tema değiştirme:** Ay/güneş ikonuna tıklayarak light/dark mod arasında geçiş yapın.
- **Veri güncelleme:** Excel dosyasını değiştirip sayfayı yenileyin.

## Dosya Yapısı

```
Dashboard-Demo/
├── index.html
├── style.css
├── script.js
├── UretimVerisi.xlsx
```

## Ekran Görüntüsü

![Dashboard Demo](screenshot.png)

## Katkı ve Lisans

Bu proje örnek ve demo amaçlıdır. Dilediğiniz gibi geliştirebilir ve kullanabilirsiniz.

---

**Not:** Excel dosyasındaki sütun adları ve veri formatı, script.js'deki veri okuma fonksiyonları