import pandas as pd
from fake_useragent import UserAgent
from tenacity import retry, stop_after_attempt, wait_exponential, retry_if_exception_type

from selenium import webdriver
from selenium.webdriver.common.by import By
import json

import random
import time
import config

user_agent = UserAgent()

class SeleniumParser:
    def __init__(self):
        self.driver = None
        self.init_driver()

    def init_driver(self):
        options = webdriver.ChromeOptions()
        options.add_argument('--headless')
        options.add_argument('--disable-blink-features=AutomationControlled')
        options.add_experimental_option("excludeSwitches", ["enable-automation"])
        options.add_experimental_option('useAutomationExtension', False)
        options.add_argument(f'--user-agent={user_agent.random}')
        
        self.driver = webdriver.Chrome(options=options)

        self.driver.execute_script("Object.defineProperty(navigator, 'webdriver', {get: () => undefined})")

    def close_driver(self):
        self.driver.quit()

    @retry(
        stop=stop_after_attempt(3),
        wait=wait_exponential(multiplier=1, min=4, max=10),
        retry=retry_if_exception_type(Exception)
    )
    def request(self, url):
        time.sleep(config.cooldown + random.uniform(0.0, config.cooldown))
        self.driver.get(url)
    
        response = self.driver.find_element(By.TAG_NAME, 'body')
        
        if response.text.split(" ")[0] == "429":
            raise Exception(response.text)

        json_data = json.loads(response.text)

        return json_data

def get_basket_id(cardid):
    for i in config.baskets.items():
        if i[1][0] <= cardid / 100000 < i[1][1]:
            return i[0]
    
    return 1

def get_card_info(cardid, parser):
    basket = get_basket_id(cardid)
    url = f"https://basket-{basket}.wbbasket.ru/vol{int(cardid/100000)}/part{int(cardid/1000)}/{cardid}/info/ru/card.json"

    data = parser.request(url)

    card = {
        "description": data.get("description", ""),
        "images": ",".join(
            [f"basket-{basket}.wbcontent.net/vol{int(cardid/100000)}/part{int(cardid/1000)}/{cardid}/images/c516x688/{i}.webp" for i in range(1, data.get("media").get("photo_count") + 1)]
            ),
        "options": data.get("options"),
    }

    return card

def is_has(l, name, feedbacks, sizes, seller):
    for i in l:
        if i.get("name") == name and i.get("feedbacks") == feedbacks and i.get("sizes") == sizes and i.get("seller") == seller:
            return True
    return False

def search_products(query, price_order, minrating, parser: SeleniumParser):
    page = 1
    items = []
    total = 99
    i = 1
    _f = True

    while total < page * 100 or _f:
        try:
            url = f"https://search.wb.ru/exactmatch/ru/common/v18/search?appType=1&curr=rub&dest=286&f14177451=15000203&hide_dflags=131072&hide_dtype=13&hide_vflags=4294967296&inheritFilters=false&lang=ru&page={page}&priceU={price_order[0]*100};{price_order[1]*100}&&query={query}&resultset=catalog&sort=rate&spp=30"

            data = parser.request(url)

            products = data.get("products", [])
            total = data.get("total")
            for p in products:
                print(i)
                if p.get("reviewRating", 0) < minrating:
                    _f = False
                    break

                cardid = p.get("id")
                cardurl = f"https://www.wildberries.ru/catalog/{p.get('id')}/detail.aspx"
                name = p.get("name")
                price = p.get("sizes", [{}])[0].get("price", {}).get("product", 0) / 100
                seller_name = p.get("supplier")
                seller_url = f"https://www.wildberries.ru/seller/{p.get('supplierId')}"
                sizes = ",".join([i.get("name") for i in p.get("sizes")])
                totalQuantity = p.get("totalQuantity")
                rating = p.get("reviewRating")
                feedbacks = p.get("feedbacks")

                if is_has(items, name, feedbacks, sizes, seller_name):
                    continue

                if not (price_order[0] <= price < price_order[1]):
                    continue
                
                try:
                    card = get_card_info(cardid, parser)
                    description = card.get("description")
                    images = card.get("images")
                    options = card.get("options")
                except Exception:
                    description = ""
                    images = ""
                    options = []


                item = {
                    "id": cardid,
                    "url": cardurl,
                    "name": name,
                    "price": price,
                    "description": description,
                    "images": images,
                    "options": options,
                    "seller_name": seller_name,
                    "seller_url": seller_url,
                    "sizes": sizes,
                    "totalQuantity": totalQuantity,
                    "rating": rating,
                    "feedbacks": feedbacks 
                }
                items.append(item)
                i+=1
                time.sleep(config.cooldown + random.uniform(0.0, config.cooldown))
        except Exception as e:
            print(e)
            break

        page += 1

    df = pd.DataFrame(items)

    parser.close_driver()

    df.to_excel(f"{query.replace(" ", "-")}_wildberries_catalog.xlsx", index=False, engine="openpyxl")

query = "пальто из натуральной шерсти"
price_order = [0, 10000]
minrating = 4.5

parser = SeleniumParser()

search_products(query, price_order, minrating, parser)