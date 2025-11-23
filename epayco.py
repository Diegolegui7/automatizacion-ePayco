from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException
import openpyxl
from openpyxl.drawing.image import Image
import os

driver = webdriver.Chrome()
driver.maximize_window()
wait = WebDriverWait(driver, 15)

wb = openpyxl.Workbook()
sheet = wb.active
sheet.title = "Resultados"
sheet.append(["Email", "Resultado", "Captura"])

usuarios = [
    (os.getenv("USER1_EMAIL"), os.getenv("USER1_PASS")),
    (os.getenv("USER2_EMAIL"), os.getenv("USER2_PASS")),
    (os.getenv("USER3_EMAIL"), os.getenv("USER3_PASS")),
    (os.getenv("LOGIN_EMAIL"), os.getenv("LOGIN_PASS")),
]

print("Usuarios cargados:")
for email, password in usuarios:
    print(f"  - {email}")

def test_login(email, password):
    driver.get("https://dashboard.epayco.com/login")

    email_input = wait.until(EC.visibility_of_element_located((By.ID, "inputEmail")))
    email_input.clear()
    email_input.send_keys(email)

    password_input = wait.until(EC.visibility_of_element_located((By.ID, "inputPassword")))
    password_input.clear()
    password_input.send_keys(password)

    try:
        wait.until(EC.invisibility_of_element_located((By.CLASS_NAME, "cont-wait")))
    except:
        pass

    btn = wait.until(EC.element_to_be_clickable((By.ID, "pruebaBtn")))
    driver.execute_script("arguments[0].click();", btn)

    try:
        wait.until(EC.presence_of_element_located((By.CLASS_NAME, "profile-name")))
        resultado = "PASS"
        nombre_img = f"captura_{email.replace('@', '_')}.png"
        driver.save_screenshot(nombre_img)
    except TimeoutException:
        resultado = "FAIL"
        nombre_img = ""

    sheet.append([email, resultado, nombre_img])

    if resultado == "PASS" and os.path.exists(nombre_img):
        img = Image(nombre_img)
        img.width = 800
        img.height = 450
        fila = sheet.max_row
        sheet.add_image(img, f"F{fila}")

for email, password in usuarios:
    if email and password:
        test_login(email, password)

wb.save("resultado_logins.xlsx")

print("Pruebas finalizadas")
