🇬🇧 [English](README.md) | 🇹🇷 **Türkçe**

# Beslenme & Antrenman Takip (Çevrimdışı Öncelikli PWA)

[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)
[![PWA](https://img.shields.io/badge/PWA-Offline--First-5A0FC8?logo=pwa&logoColor=white)](https://horaciahidir.github.io/beslenme-takip-pwa/)
[![OCR](https://img.shields.io/badge/OCR-Tesseract.js%20v5-3776AB)](https://github.com/naptha/tesseract.js)
[![Sync](https://img.shields.io/badge/Sync-Google%20Sheets%20%2F%20Apps%20Script-34A853?logo=googlesheets&logoColor=white)](Code.gs)
[![Live Demo](https://img.shields.io/badge/Canl%C4%B1%20Demo-GitHub%20Pages-FF6B1A)](https://horaciahidir.github.io/beslenme-takip-pwa/)

Günlük beslenme, antrenman ve makro takibi için geliştirilmiş; çevrimdışı çalışan, tarayıcı içi **Tesseract.js v5** OCR (Huawei Sağlık ekran görüntüsü okuma), CSV dışa aktarım ve **Google Apps Script** üzerinden **Google Sheets** senkronizasyonu sunan mobil öncelikli, karanlık temalı **Progressive Web App (PWA)**.

🌐 **Canlı Uygulama:** [horaciahidir.github.io/beslenme-takip-pwa](https://horaciahidir.github.io/beslenme-takip-pwa/)

---

## Mimari

```mermaid
flowchart LR
    UI["Mobil Öncelikli Karanlık PWA (index.html / app.js)"] --> SW["Service Worker (sw.js — Çevrimdışı Önbellek)"]
    UI --> Local["localStorage + Çevrimdışı Senkron Kuyruğu"]
    UI --> OCR["İstemci İçi OCR (Tesseract.js v5 — Huawei Sağlık SS)"]
    Local <-->|"POST ekleme / silme (ID + fallback)"| GAS["Google Apps Script (Code.gs)"]
    GAS <--> Sheet["Google Sheets Kayıt Tablosu"]
```

---

## Öne Çıkan Özellikler

- **Çevrimdışı Öncelikli PWA (`sw.js` + `manifest.json`):** Android/iOS ana ekranına kurulabilir; temel dosyaları önbelleğe alır ve internet yokken kayıtları `localStorage` kuyruğunda bekletir.
- **Hızlı Öğün & Antrenman Kaydı:**
  - **Tek Dokunuşlu Hazır Menü:** Sık tüketilen öğünleri bottom-sheet menüden anında ekler.
  - **Manuel / KYK Yemeği Girişi:** Kalori, protein, karbonhidrat, yağ ve not alanlarıyla özel öğün kaydı.
  - **Antrenman Kaydı + İstemci İçi OCR:** Huawei Sağlık ekran görüntüsünü doğrudan uygulama içinden yükleyin; `Tesseract.js v5` sunucusuz olarak tarayıcıda analiz eder.
- **Günlük Makro & Enerji Hedefleri:** Bazal metabolizma (`baseMetabolism`), günlük temel aktivite (`dailyActivityBase`), aktif spor harcaması ve protein hedefini takip eder.
- **Geri Alma & Güvenilir Silme/Senkronizasyon:** **3.5 saniyelik geri alma (undo) bildirimi** sunar ve Google Sheets kayıtlarını benzersiz `ID` ile (eski ID'siz satırlar için görünen değer fallback eşleşmesiyle) ekler/siler.
- **CSV İndirme:** Tüm beslenme ve antrenman kayıtlarını tek tuşla CSV olarak dışa aktarır.
- **Derleme Adımı Yok:** Saf HTML, CSS ve JavaScript — GitHub Pages (`.nojekyll`) üzerinde doğrudan yayınlanır.

---

## Kendi Google Sheets Altyapını Kurma

1. Yeni bir Google Sheets tablosu açıp **Uzantılar → Apps Komut Dosyası** bölümüne girin.
2. [`Code.gs`](Code.gs) dosyasının içeriğini yapıştırıp kaydedin.
3. **Dağıt → Yeni dağıtım → Tür: Web uygulaması** (`Çalıştıran: Ben`) seçerek dağıtın ve aldığınız Web App URL'sini kopyalayın.
4. PWA içindeki **Ayarlar** menüsüne **kendi** Web App URL'nizi yapıştırıp kaydedin.

> **Güvenlik Notu:** Kendi kopyanızı herkese açık bir repoda yayınlarken kişisel Web App URL'nizi kaynak koduna gömmemeye ve `Code.gs` içine basit bir gizli anahtar (token) kontrolü eklemeye özen gösterin.

---

## Proje Dizin Yapısı

```text
beslenme-takip-pwa/
├── index.html       # Mobil öncelikli arayüz ve bottom-sheet pencereleri
├── styles.css       # Karanlık temalı duyarlı (responsive) stiller
├── app.js           # Kayıt mantığı, makro hesapları, OCR ve çevrimdışı senkron kuyruğu
├── Code.gs          # Google Sheets ekleme/silme için Google Apps Script kodu
├── sw.js            # Çevrimdışı önbellekleme Service Worker dosyası
├── manifest.json    # PWA Web App Manifest tanımı
├── icons/           # 192×192, 512×512 PNG ve SVG uygulama ikonları
└── .nojekyll        # GitHub Pages için doğrudan statik yayınlama
```

---

## Geliştirici

**Ahmet Hıdır** — Makine Mühendisliği Öğrencisi · Otomotiv, HPDC ve Mühendislik AI Otomasyonu  
[Portföy (`mrhidir.com.tr`)](https://mrhidir.com.tr) · [LinkedIn](https://www.linkedin.com/in/ahmet-hidir-1266a7262) · [GitHub (`@HoraciaHidir`)](https://github.com/HoraciaHidir)

## Lisans

Bu proje [MIT Lisansı](LICENSE) altında lisanslanmıştır.
