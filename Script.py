from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.keys import Keys
import openpyxl
import time

START_LOCATION = "Bhandup West, Mumbai"
DESTINATION = "91 Springboard, Vikhroli"
EXCEL_FILE = "driving_instructions.xlsx"
SCREENSHOT_FILE = "google_maps_screenshot.png"

options = webdriver.ChromeOptions()
options.add_argument("--start-maximized")
driver = webdriver.Chrome(options=options)
wait = WebDriverWait(driver, 20)

try:
    driver.get("https://maps.google.com")
    directions_btn = wait.until(EC.element_to_be_clickable((
        By.XPATH,
        "//button[@data-value='Directions' or contains(@aria-label,'Directions')]"
    )))
    directions_btn.click()

    inputs = wait.until(EC.presence_of_all_elements_located((
        By.CLASS_NAME, "tactile-searchbox-input"
    )))
    inputs[0].send_keys(START_LOCATION)
    inputs[1].send_keys(DESTINATION + Keys.ENTER)

    panel = wait.until(EC.presence_of_element_located((
        By.XPATH,
        "//div[contains(@aria-label,'Directions from') or @role='region']"
    )))

    for _ in range(5):
        driver.execute_script("arguments[0].scrollBy(0, 300);", panel)
        time.sleep(0.5)

    step_elements = driver.find_elements(By.XPATH,
        "//div[@role='listitem']//div[contains(@aria-label,'Step') or contains(@class,'step')]//span"
    )
    instructions = [el.text for el in step_elements if el.text.strip()]

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Driving Instructions"
    ws.append(["Step", "Instruction"])
    for idx, instr in enumerate(instructions, start=1):
        ws.append([idx, instr])
    wb.save(EXCEL_FILE)

    driver.save_screenshot(SCREENSHOT_FILE)
    print(f"Instructions saved to {EXCEL_FILE}, screenshot saved to {SCREENSHOT_FILE}")

finally:
    driver.quit()