from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
import time
import pandas as pd

# ChromeDriver ayarý
service = Service("chromedriver.exe")  # chromedriver yolunu buraya ekle
driver = webdriver.Chrome(service=service)

try:
    # Mercedes portal giriþ sayfasýna git
    driver.get("https://mercedes-portal-url.com/login")

    # Kullanýcý adý ve þifreyi gir
    username = driver.find_element(By.ID, "username")
    password = driver.find_element(By.ID, "password")

    username.send_keys("kullanici_adi")
    password.send_keys("sifre")
    password.send_keys(Keys.RETURN)

    # Günlük sevkiyatlar sayfasýna git
    WebDriverWait(driver, 15).until(
        EC.presence_of_element_located((By.ID, "menu-shipments"))
    )
    driver.get("https://mercedes-portal-url.com/daily-shipments")

    # Tabloyu bul ve satýrlarý çek
    WebDriverWait(driver, 15).until(
        EC.presence_of_element_located((By.XPATH, "//table"))
    )

    rows = driver.find_elements(By.XPATH, "//table/tbody/tr")

    # Verileri sakla
    data = []
    for row in rows:
        cols = row.find_elements(By.TAG_NAME, "td")
        data.append([col.text for col in cols])

    # DataFrame'e çevir ve Excel'e kaydet
    df = pd.DataFrame(data, columns=["Sevkiyat No", "Tarih", "Depo", "Ürün", "Miktar"])
    df.to_excel("gunluk_sevkiyatlar.xlsx", index=False)

    print("Günlük sevkiyatlar Excel'e kaydedildi.")

finally:
    time.sleep(5)
    driver.quit()



