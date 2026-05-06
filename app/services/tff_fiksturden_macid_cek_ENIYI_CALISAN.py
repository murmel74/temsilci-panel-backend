# -*- coding: utf-8 -*-
"""
TFF Fikstür Linki Bul + macId Detay Linklerini Çıkar

Bu kod iki çalışan kodun birleştirilmiş halidir:

1) tff_fikstur_linki_bul.py:
   - Kullanıcıya organizasyon sorar
   - Seçilen organizasyonun fikstür / puan cetveli linkini bulur

2) deneme.py:
   - Bulunan fikstür linkine gider
   - Sayfayı aşağı kaydırır
   - macId içeren maç detay linklerini çıkarır
   - Excel'e yazar

Çalıştırma:
    python tff_fiksturden_macid_cek.py

Kurulum:
    pip install selenium webdriver-manager pandas openpyxl
"""

import re
import time
import pandas as pd

from urllib.parse import urlparse, parse_qs

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.service import Service
from webdriver_manager.chrome import ChromeDriverManager


LIGLER_URL = "https://www.tff.org/default.aspx?pageID=86"
KUPALAR_URL = "https://www.tff.org/default.aspx?pageID=88"

SECENEKLER = {
    "1": "Süper Lig",
    "2": "1. Lig",
    "3": "2. Lig",
    "4": "3. Lig",
    "5": "Türkiye Kupası",
}


def normalize_text(text):
    text = text or ""
    text = text.lower()
    text = text.replace("ı", "i").replace("ğ", "g").replace("ü", "u")
    text = text.replace("ş", "s").replace("ö", "o").replace("ç", "c")
    text = re.sub(r"\s+", " ", text).strip()
    return text


def tum_linkleri_al(driver):
    linkler = []

    for a in driver.find_elements(By.TAG_NAME, "a"):
        try:
            text = normalize_text(a.text)
            href = a.get_attribute("href")

            if href:
                linkler.append({
                    "text": text,
                    "href": href
                })
        except Exception:
            pass

    return linkler


def hedef_ana_link_bul(driver, organizasyon):
    """
    Ligler/Kupalar ana sayfasında organizasyonun ana linkini bulur.
    Sponsor ismine takılmaz:
    Trendyol Süper Lig -> Süper Lig
    Nesine 2. Lig -> 2. Lig
    Ziraat Türkiye Kupası -> Türkiye Kupası
    """

    if organizasyon == "Türkiye Kupası":
        driver.get(KUPALAR_URL)
        hedef = "turkiye kupasi"
    else:
        driver.get(LIGLER_URL)

        if organizasyon == "Süper Lig":
            hedef = "super lig"
        elif organizasyon == "1. Lig":
            hedef = "1. lig"
        elif organizasyon == "2. Lig":
            hedef = "2. lig"
        elif organizasyon == "3. Lig":
            hedef = "3. lig"
        else:
            raise ValueError("Bilinmeyen organizasyon")

    time.sleep(3)

    adaylar = []

    for item in tum_linkleri_al(driver):
        text = item["text"]
        href = item["href"]

        if hedef in text:
            adaylar.append((text, href))

    if not adaylar:
        raise RuntimeError(f"{organizasyon} ana linki bulunamadı.")

    # En kısa metin genellikle sol menüdeki ana organizasyon linkidir.
    adaylar.sort(key=lambda x: len(x[0]))

    return adaylar[0][1]


def fikstur_linki_bul(driver, organizasyon):
    ana_link = hedef_ana_link_bul(driver, organizasyon)

    driver.get(ana_link)
    time.sleep(3)

    # Bazı liglerde ana link doğrudan fikstür/puan cetveli sayfası olabilir.
    mevcut_url = driver.current_url

    adaylar = []

    for item in tum_linkleri_al(driver):
        text = item["text"]
        href = item["href"]

        # Süper Lig ve Türkiye Kupası gibi sayfalarda sol menüde
        # "Puan Cetveli ve Fikstür" bağlantısı aranır.
        if "puan cetveli" in text and "fikstur" in text:
            adaylar.append((text, href))

        # Bazı sayfalarda "maç takvimi" geçebilir.
        elif "mac takvimi" in text:
            adaylar.append((text, href))

    if adaylar:
        adaylar.sort(key=lambda x: len(x[0]))
        return adaylar[0][1]

    # Eğer ayrı link bulunamadıysa ana sayfanın kendisi fikstür sayfası kabul edilir.
    return mevcut_url


def kullanici_secimi_al():
    print("\nHangi organizasyon için maç detay linkleri çıkarılsın?")
    print("1 - Süper Lig")
    print("2 - 1. Lig")
    print("3 - 2. Lig")
    print("4 - 3. Lig")
    print("5 - Türkiye Kupası")
    print("6 - Hepsi")
    print("\nTek seçim örnek: 4")
    print("Çoklu seçim örnek: 1,3,5")

    cevap = input("\nSeçiminiz: ").strip()

    if cevap == "6":
        return list(SECENEKLER.values())

    secilenler = []

    for parca in cevap.split(","):
        parca = parca.strip()
        if parca in SECENEKLER:
            secilenler.append(SECENEKLER[parca])

    if not secilenler:
        raise RuntimeError("Geçerli seçim yapılmadı.")

    return secilenler


def sayfayi_asagi_kaydir(driver):
    """
    deneme.py içindeki kritik kaydırma bölümü.
    """
    for i in range(5):
        driver.execute_script("window.scrollTo(0, document.body.scrollHeight);")
        time.sleep(2)


def macid_linklerini_cek(driver, url, organizasyon):
    """
    deneme.py içindeki macId çekme mantığı.
    url artık elle girilmiyor; fikstur_linki_bul() fonksiyonundan geliyor.
    """

    print(f"\n>>> {organizasyon} için macId linkleri çekiliyor...")
    print(f"URL: {url}")

    driver.get(url)
    time.sleep(5)

    sayfayi_asagi_kaydir(driver)

    all_links = driver.find_elements(By.TAG_NAME, "a")

    temiz_linkler = set()

    for link in all_links:
        href = link.get_attribute("href")

        if href and "macId" in href:
            href = href.replace("pageID", "pageId")

            parsed = urlparse(href)
            params = parse_qs(parsed.query)

            if "macId" in params:
                mac_id = params["macId"][0]
                temiz_link = f"https://www.tff.org/Default.aspx?pageId=29&macId={mac_id}"
                temiz_linkler.add(temiz_link)

    print(f"{organizasyon} bulunan link sayısı: {len(temiz_linkler)}")

    return temiz_linkler


def main():
    secilenler = kullanici_secimi_al()

    driver = webdriver.Chrome(service=Service(ChromeDriverManager().install()))

    tum_sonuclar = []
    tum_detay_linkleri = set()

    try:
        for organizasyon in secilenler:
            print(f"\n>>> {organizasyon} için fikstür linki aranıyor...")

            fikstur_linki = fikstur_linki_bul(driver, organizasyon)

            print(f"{organizasyon} fikstür linki: {fikstur_linki}")

            detay_linkleri = macid_linklerini_cek(driver, fikstur_linki, organizasyon)

            for detay_linki in detay_linkleri:
                tum_detay_linkleri.add(detay_linki)
                tum_sonuclar.append({
                    "Organizasyon": organizasyon,
                    "Fikstür Linki": fikstur_linki,
                    "Detay Linki": detay_linki
                })

    finally:
        driver.quit()

    # Tekilleştir
    df = pd.DataFrame(tum_sonuclar)

    if df.empty:
        print("\nHiç macId linki bulunamadı.")
        return

    df = df.drop_duplicates(subset=["Detay Linki"])
    df = df.sort_values(by=["Organizasyon", "Detay Linki"])

    df.to_excel("tff_detay_linkleri.xlsx", index=False)

    print("\nTAMAMLANDI ✅")
    print(f"Toplam benzersiz link sayısı: {len(df)}")
    print("Excel oluşturuldu: tff_detay_linkleri.xlsx")


if __name__ == "__main__":
    main()
