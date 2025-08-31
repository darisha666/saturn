from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
import time

USERNAME = "Darina"
PASSWORD = "?sMhOM"

def test_liter(liter: str) -> str:
    driver = webdriver.Chrome()
    driver.get("https://asbrok.kz/")  # пример URL, уточни его

    # Авторизация
    driver.find_element(By.ID, "username").send_keys(USERNAME)
    driver.find_element(By.ID, "password").send_keys(PASSWORD)
    driver.find_element(By.ID, "submit").click()
    time.sleep(2)

    # Поиск литера
    search_box = driver.find_element(By.ID, "literSearch")
    search_box.clear()
    search_box.send_keys(liter)
    search_box.send_keys(Keys.RETURN)
    time.sleep(2)

    # Проверка статуса
    try:
        status = driver.find_element(By.ID, "status").text
        if "под охраной" in status.lower():
            result = "ok"
        else:
            result = "fail"
    except:
        result = "fail"

    driver.quit()
    return result
