from fake_useragent import UserAgent
from bs4 import BeautifulSoup
import requests
from selenium import webdriver
from selenium.webdriver.common.by import By

import main



def Fmain2(path):
    exc = main.Excel(path, False)
    exc.setListrow("A2", "C4")
    def parsePrice(productList):
        id = 1
        for row in productList:
            id += 1
            article = row[0]
            url = 'https://www.villeroy-boch.de/shop/home'
            response = requests.get(url, headers={'User-Agent': UserAgent().chrome})
            if response.status_code == 200:
                price = 0
                bs = BeautifulSoup(response.text, "lxml")
                if not bs.find('div', 'set-price-summary') is None:
                    listPrice = bs.findAll('td', 'price-container')
                    for i in range(0, len(listPrice)):
                        price += float(listPrice[i].find('span', 'value')['content'])
                else:
                    try:
                        price = float(bs.find('div', 'prices-add-to-cart-actions').find('span', 'price-content').find('span', 'value')['content'])
                    except:
                        price = 'N/A'
                    finally:
                        main.ws['C{0}'.format(id)] = bs.find('span', 'product-availability-message-item-text')['value']
                exc.ws['B{0}'.format(id)] = price

            else:
                exc.ws['B{0}'.format(id)] = '0'
                exc.ws['C{0}'.format(id)] = '404'

    parsePrice(exc.listrow)
    exc.save_and_close_file(path)

def Fmain(path):
    exc = main.Excel(path, False)
    exc.setListrow("A1", "C3022")
    # PROXY = "196.19.11.122:8000"
    # chrome_options = webdriver.ChromeOptions()
    # chrome_options.add_argument('--proxy-server=%s' % PROXY)
    # driver = webdriver.Chrome(options=chrome_options)
    driver = webdriver.Chrome()
    def parsePrice(productList):
        id = 0
        for row in productList:
            id += 1
            article = row[0]
            url = 'https://www.villeroy-boch.de/shop/{0}.html'.format(article)
            driver.get(url)
            try:
                #driver.find_element(By.CLASS_NAME, 'site-heading-title')
                driver.find_element(By.CLASS_NAME, 'css-gz3kuv')
                exc.ws['B{0}'.format(id)] = '0'
                exc.ws['C{0}'.format(id)] = '404'
            except:
                try:
                    driver.find_element(By.CLASS_NAME, 'set-price-summary')
                    listPrice = driver.find_elements(By.CLASS_NAME, 'price-container')
                    for i in range(0, len(listPrice)):
                        price += float(listPrice[i].find_element(By.CLASS_NAME, 'value').get_attribute('content'))
                        exc.ws['C{0}'.format(id)] = 'grouped'
                except:
                    try:
                        #exc.ws['C{0}'.format(id)] = driver.find_element(By.CLASS_NAME,'product-availability-message-item-text').text
                        exc.ws['C{0}'.format(id)] = driver.find_element(By.CLASS_NAME,'css-1wlh7ng').text
                        #price = float(driver.find_element(By.CLASS_NAME, 'prices-add-to-cart-actions').find_element(By.CLASS_NAME, 'price-content').find_element(By.CLASS_NAME, 'value').get_attribute('content'))
                        price = driver.find_element(By.CLASS_NAME, 'css-gai2mc').text
                    except:
                        try:
                            price = driver.find_element(By.CLASS_NAME, 'css-11esphl').text
                        except:
                            price = 'N/A'


                finally:
                    exc.ws['B{0}'.format(id)] = price


    parsePrice(exc.listrow)
    exc.save_and_close_file(path)
    driver.quit()