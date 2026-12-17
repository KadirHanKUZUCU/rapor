# Tilos Travel • Rapor AI

12 aylık hat ve firma bazlı yolcu verilerini Excel dosyalarından otomatik analiz eden, interaktif grafiklerle görselleştiren ve `TABLO` sayfasını dinamik Excel formülleriyle doldurup dışa aktaran Python (FastAPI + OpenPyXL + Chart.js) web paneli.

## Özellikler
- **Hat Bazlı Filtreleme:** Fethiye–Rodos, Kuşadası–Samos, Bodrum–Kos, Çeşme–Sakız ve Bodrum–Leros hatları için anlık filtreleme
- **İnteraktif Grafikler:** 12 aylık sezon/rekabet trendi, firma pazar payı (Doughnut), 5 hat karşılaştırması ve aylık hat yoğunluk dağılımı
- **TABLO Önizleme & Dinamik Excel Export:** `TABLO` sayfasını 12 aylık dinamik Excel formülleriyle doldurulmuş `.xlsx` olarak tek tıkla indirme
- **Sürükle-Bırak Excel Yükleme:** Yeni yıllık yolcu Excel dosyalarını tarayıcıdan anında analiz etme
- **Otomatik Veri Denetimi:** Sayfa adı boşlukları ve üst/alt tablo çapraz toplam farklarını otomatik tespit

## Kurulum & Çalıştırma

```bash
pip install -r requirements.txt
python run.py
```

Ardından tarayıcıdan `http://127.0.0.1:8000` adresini açın.
