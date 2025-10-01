from selenium import webdriver
from selenium.webdriver.common.by import By
import openpyxl
from sqlalchemy import create_engine
engine=create_engine('postgresql://postgres:karan9630@localhost:5432/postgres')
conn=engine.connect() 

driver=webdriver.Chrome()

driver.get('https://www.flipkart.com/')

import time

time.sleep(6)
driver.maximize_window()

driver.find_element(By.CLASS_NAME,'Pke_EE').send_keys('laptop') 
driver.find_element(By.CSS_SELECTOR,'#container > div > div.q8WwEU > div > div > div > div > div > div > div > div > div > div._2nl6Ch.k2FAh4 > div > div > header > div._3ZqtNW > div._3NorZ0._3jeYYh > form > div > button > svg').click()
time.sleep(3)
 


wb=openpyxl.Workbook()  
sheet=wb.active
sheet.title='laptop details'
sheet.append(['Title','Processor','Ram','Window','Disk','Display','Extra','Warrenty'])

titles=driver.find_elements(By.CLASS_NAME,'KzDlHZ')
content=driver.find_elements(By.CLASS_NAME,'G4BRas')

for t,c in zip(titles,content):
        processor = ram = window = disk = display = extra = warrenty = ""
        spec=c.find_elements(By.TAG_NAME,'li')
        for i in spec:
            text=i.text
            if 'Processor' in text:
                processor=text
            elif 'RAM' in text:
                ram=text
            elif 'Windows' in text:
                window=text
            elif 'SSD' in text:
                disk=text
            elif "Display" in text:
                display=text
            elif 'Warranty' in text:
                warrenty=text
            else:
                extra=text
            
        sheet.append([t.text,processor,ram,window,disk,display,extra,warrenty])

wb.save('laptop_details1.xlsx')

breakpoint()



