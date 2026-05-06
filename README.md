# TemsilciPanel

TemsilciPanel, TFF maç sayfalarından temsilci görev verilerini çekmek, analiz etmek, Excel/PDF çıktıları üretmek ve masaüstü panel üzerinde filtrelenebilir şekilde göstermek için geliştirilmiş bir Python + Tkinter masaüstü uygulamasıdır.

## Özellikler

- Link Excel dosyasından URL okuma
- TFF maç sayfalarından veri çekme
- Temsilci, lig, hafta, sezon, klasman bazlı analiz
- Excel çıktısı oluşturma
- PDF çıktısı oluşturma
- Uygulama içi dashboard / panel görünümü
- Çoklu filtreleme
- Top 10 renklendirme
- Hafta çizelgesi
- Cache sistemi ile daha önce çekilen sayfaları tekrar kullanma
- EXE olarak çalıştırılabilme

## Proje Yapısı

```text
TemsilciPanel/
├─ app/
│  ├─ ui/
│  ├─ core/
│  ├─ services/
│  ├─ utils/
│  └─ assets/
├─ data/
│  ├─ input/
│  ├─ output/
│  ├─ cache/
│  └─ temp/
├─ installer/
├─ docs/
├─ tests/
├─ app.py
├─ requirements.txt
└─ .gitignore

## Sürüm

Geçerli sürüm: `v1.0.0`