# -*- coding: utf-8 -*-

import time
import random
import json
import urllib.parse
import re
import os
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.edge.options import Options as EdgeOptions
from selenium.webdriver.chrome.options import Options as ChromeOptions
from selenium.webdriver.edge.service import Service as EdgeService
from selenium.webdriver.chrome.service import Service as ChromeService
from selenium.common.exceptions import InvalidSessionIdException, WebDriverException
from webdriver_manager.chrome import ChromeDriverManager
from webdriver_manager.microsoft import EdgeChromiumDriverManager
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment


class WildberriesParser:
    def __init__(self, headless=False):
        """
        Инициализация парсера
        headless=False - браузер виден (рекомендуется)
        headless=True - браузер скрыт
        """
        self.base_url = "https://www.wildberries.ru"
        self.headless = headless
        self.driver = None
        self._setup_driver()

    def _setup_driver(self):
        """Настройка браузера (Chrome или Edge)"""
        driver_created = False
        
        # Пробуем Chrome
        try:
            chrome_options = ChromeOptions()
            if self.headless:
                chrome_options.add_argument("--headless")
            chrome_options.add_argument("--disable-blink-features=AutomationControlled")
            chrome_options.add_experimental_option("excludeSwitches", ["enable-automation"])
            chrome_options.add_experimental_option('useAutomationExtension', False)
            chrome_options.add_argument("--user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36")
            
            service = ChromeService(ChromeDriverManager().install())
            self.driver = webdriver.Chrome(service=service, options=chrome_options)
            driver_created = True
            print("Используется Chrome браузер")
        except Exception:
            pass
        
        # Пробуем Edge
        if not driver_created:
            try:
                edge_options = EdgeOptions()
                if self.headless:
                    edge_options.add_argument("--headless")
                edge_options.add_argument("--disable-blink-features=AutomationControlled")
                edge_options.add_experimental_option("excludeSwitches", ["enable-automation"])
                edge_options.add_experimental_option('useAutomationExtension', False)
                
                # Пробуем встроенный драйвер
                try:
                    self.driver = webdriver.Edge(options=edge_options)
                    driver_created = True
                    print("Используется Edge браузер")
                except Exception:
                    # Пробуем найти Edge по пути
                    edge_paths = [
                        os.path.expanduser("~\\AppData\\Local\\Microsoft\\Edge\\Application\\msedge.exe"),
                        "C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe",
                        "C:\\Program Files\\Microsoft\\Edge\\Application\\msedge.exe",
                    ]
                    for edge_path in edge_paths:
                        if os.path.exists(edge_path):
                            edge_options.binary_location = edge_path
                            try:
                                self.driver = webdriver.Edge(options=edge_options)
                                driver_created = True
                                print(f"Используется Edge браузер (путь: {edge_path})")
                                break
                            except Exception:
                                continue
            except Exception:
                pass
        
        if not driver_created:
            raise Exception("Не удалось найти Chrome или Edge браузер. Установите один из них.")
        
        # Убираем признаки автоматизации
        self.driver.execute_script("Object.defineProperty(navigator, 'webdriver', {get: () => undefined})")
        self.driver.set_window_size(1920, 1080)
    
    def _check_session(self):
        """Проверка валидности сессии браузера"""
        try:
            self.driver.current_url
            return True
        except (InvalidSessionIdException, WebDriverException):
            return False
    
    def _reconnect_driver(self):
        """Переподключение к браузеру при потере сессии"""
        print(" Сессия браузера потеряна, переподключаемся...")
        try:
            if self.driver:
                try:
                    self.driver.quit()
                except:
                    pass
        except:
            pass
        
        self._setup_driver()
        print(" Браузер переподключен")

    def get_products_from_page(self, query, page):
        """Получение товаров со страницы поиска"""
        try:
            # Проверяем валидность сессии перед использованием
            if not self._check_session():
                print(" Сессия потеряна, переподключаемся...")
                self._reconnect_driver()
            
            encoded_query = urllib.parse.quote(query)
            search_url = f"{self.base_url}/catalog/0/search.aspx?search={encoded_query}&page={page}"
            
            print(f"Открываем страницу: {search_url}")
            self.driver.get(search_url)
            
            print("Ожидание загрузки страницы...")
            time.sleep(random.uniform(8, 12))
            
            # Ждем появления товаров
            try:
                WebDriverWait(self.driver, 15).until(
                    EC.presence_of_element_located((By.CLASS_NAME, "product-card"))
                )
                print("Товары найдены на странице")
            except:
                print("Предупреждение: товары не найдены через селектор, но продолжаем...")
            
            time.sleep(3)
            
            products = []
            
            # Пробуем получить JSON из window.__STATE__
            try:
                state = self.driver.execute_script("return window.__STATE__;")
                if state and isinstance(state, dict):
                    for key, value in state.items():
                        if isinstance(value, dict) and "products" in value:
                            products = value["products"]
                            if products:
                                print(f"Найдены товары в JSON (ключ: {key})")
                                break
            except:
                pass
            
            # Если JSON не сработал - парсим карточки из DOM
            if not products:
                # Пробуем различные селекторы для поиска карточек товаров
                card_selectors = [
                    "[data-card-index]",
                    ".product-card",
                    "article[data-nm-id]",
                    "article[data-nm_id]",
                    "[data-nm-id]",
                    "[data-nm_id]",
                    ".product-card__wrapper",
                    ".product-card__link",
                    "[class*='product-card']",
                    "[class*='product-item']",
                    "div[data-card-index]",
                    "article.product-card"
                ]
                
                cards = []
                for selector in card_selectors:
                    try:
                        found_cards = self.driver.find_elements(By.CSS_SELECTOR, selector)
                        if found_cards:
                            cards = found_cards
                            print(f"Найдено карточек через селектор '{selector}': {len(cards)}")
                            break
                    except:
                        continue
                
                if not cards:
                    print("Предупреждение: карточки товаров не найдены ни одним селектором")
                    # Пробуем найти любые ссылки на товары
                    try:
                        product_links = self.driver.find_elements(By.CSS_SELECTOR, "a[href*='/catalog/'][href*='/detail']")
                        print(f"Найдено ссылок на товары: {len(product_links)}")
                        if product_links:
                            # Извлекаем ID из ссылок
                            for link in product_links[:50]:  # Ограничиваем до 50
                                try:
                                    href = link.get_attribute("href")
                                    match = re.search(r'/catalog/(\d+)/', href)
                                    if match:
                                        product_id = match.group(1)
                                        products.append({"id": product_id, "nmId": product_id})
                                except:
                                    continue
                    except:
                        pass
                
                print(f"Найдено карточек в DOM: {len(cards)}")
                
                # Если товары уже найдены через ссылки, пропускаем парсинг карточек
                if products:
                    print(f"Товары найдены через ссылки: {len(products)}")
                else:
                    # Парсим карточки
                    for card in cards:
                        try:
                            product_data = {}
                            
                            # ID товара
                            product_id = (
                                card.get_attribute("data-nm-id") or
                                card.get_attribute("data-card-index") or
                                card.get_attribute("id")
                            )
                            
                            if not product_id:
                                try:
                                    link = card.find_element(By.CSS_SELECTOR, "a[href*='/catalog/']")
                                    href = link.get_attribute("href")
                                    match = re.search(r'/catalog/(\d+)/', href)
                                    if match:
                                        product_id = match.group(1)
                                except:
                                    pass
                            
                            if not product_id:
                                continue
                            
                            # Сохраняем ID как строку
                            product_data["id"] = str(product_id).strip()
                            product_data["nmId"] = product_data["id"]  # Дублируем для совместимости
                            
                            # Название - используем более специфичные селекторы
                            name_selectors = [
                                ".product-card__name",
                                ".product-card__brand-name + .product-card__name",
                                "a.product-card__name",
                                "a[href*='/catalog/'][href*='/detail']",
                                ".product-card__link",
                                "h3.product-card__name",
                                "h4.product-card__name"
                            ]
                            # Список слов, которые не должны быть в названии товара (навигация)
                            navigation_words = ["главная", "каталог", "корзина", "избранное", "профиль", "вход", "регистрация"]
                            
                            for selector in name_selectors:
                                try:
                                    name_elem = card.find_element(By.CSS_SELECTOR, selector)
                                    name_text = name_elem.text.strip()
                                    # Проверяем, что это не навигационный элемент
                                    if (name_text and 
                                        len(name_text) > 3 and 
                                        name_text.lower() not in navigation_words and
                                        not name_text.lower().startswith("главная")):
                                        product_data["name"] = name_text
                                        break
                                except:
                                    continue
                            
                            # Если не нашли через специфичные селекторы, пробуем найти ссылку внутри карточки
                            if "name" not in product_data:
                                try:
                                    # Ищем ссылку на товар внутри карточки (не в header/footer)
                                    links = card.find_elements(By.CSS_SELECTOR, "a[href*='/catalog/'][href*='/detail']")
                                    for link in links:
                                        # Проверяем, что ссылка не в навигации
                                        parent_classes = link.get_attribute("class") or ""
                                        if "breadcrumb" not in parent_classes.lower() and "nav" not in parent_classes.lower():
                                            name_text = link.text.strip()
                                            if (name_text and 
                                                len(name_text) > 3 and 
                                                name_text.lower() not in navigation_words):
                                                product_data["name"] = name_text
                                                break
                                except:
                                    pass
                            
                            if "name" not in product_data:
                                product_data["name"] = ""
                            
                            # Цена
                            price_selectors = [".price", ".product-card__price", "[class*='price']"]
                            product_data["price"] = None
                            for selector in price_selectors:
                                try:
                                    price_elem = card.find_element(By.CSS_SELECTOR, selector)
                                    price_text = price_elem.text.strip()
                                    m = re.search(r'(\d[\d\s]{2,})\s*₽', price_text)
                                    if m:
                                        product_data["price"] = float(m.group(1).replace(" ", ""))
                                        break
                                except:
                                    continue
                            
                            # Рейтинг - пробуем несколько способов
                            product_data["rating"] = None
                            rating_selectors = [
                                # Специфичные селекторы для карточек Wildberries
                                "[class*='product-rating__value']",
                                "[class*='rating__value']",
                                "[class*='card-rating__value']",
                                "[class*='wb-rating__value']",
                                # Общие селекторы
                                "[class*='rating']",
                                "[class*='star']",
                                "[data-rating]",
                                "[data-rating-value]",
                                "[data-value]",
                                "[itemprop='ratingValue']",
                                ".product-rating",
                                ".rating-value",
                                "[class*='product-card-rating']"
                            ]
                            
                            for selector in rating_selectors:
                                try:
                                    rating_elem = card.find_element(By.CSS_SELECTOR, selector)
                                    # Пробуем разные способы получения рейтинга (расширенный список)
                                    rating_text = (rating_elem.get_attribute("data-rating") or 
                                                 rating_elem.get_attribute("data-rating-value") or
                                                 rating_elem.get_attribute("data-value") or
                                                 rating_elem.get_attribute("value") or
                                                 rating_elem.get_attribute("aria-label") or 
                                                 rating_elem.get_attribute("title") or
                                                 rating_elem.get_attribute("content") or
                                                 rating_elem.text or 
                                                 rating_elem.get_attribute("innerText") or
                                                 rating_elem.get_attribute("textContent") or "")
                                    
                                    if rating_text:
                                        # Ищем число с запятой или точкой (улучшенные паттерны)
                                        rating_patterns = [
                                            r'(\d+[.,]\d+)\s*из\s*5',  # "4.5 из 5"
                                            r'(\d+[.,]\d+)\s*★',  # "4.5 ★"
                                            r'★\s*(\d+[.,]\d+)',  # "★ 4.5"
                                            r'(\d+[.,]\d+)',  # Просто число
                                            r'(\d+)'  # Целое число
                                        ]
                                        
                                        for pattern in rating_patterns:
                                            rating_match = re.search(pattern, str(rating_text).replace(',', '.'), re.IGNORECASE)
                                            if rating_match:
                                                val = float(rating_match.group(1).replace(',', '.'))
                                                # Нормализуем рейтинг
                                                if val > 5 and val <= 10:
                                                    val = val / 2
                                                elif val > 10:
                                                    val = val / 10
                                                # Проверяем, что рейтинг в разумных пределах (0-5)
                                                if 0 <= val <= 5:
                                                    product_data["rating"] = val
                                                    break
                                        if product_data["rating"] is not None:
                                            break
                                except:
                                    continue
                            
                            # Дополнительный поиск: ищем рейтинг в тексте всей карточки
                            if product_data["rating"] is None:
                                try:
                                    card_text = card.text
                                    rating_patterns = [
                                        r'(\d+[.,]\d+)\s*из\s*5',
                                        r'(\d+[.,]\d+)\s*★',
                                        r'★\s*(\d+[.,]\d+)',
                                        r'рейтинг[:\s]*(\d+[.,]\d+)',
                                        r'rating[:\s]*(\d+[.,]\d+)',
                                        r'(\d+[.,]\d+)'
                                    ]
                                    for pattern in rating_patterns:
                                        match = re.search(pattern, card_text, re.IGNORECASE)
                                        if match:
                                            val = float(match.group(1).replace(',', '.'))
                                            if val > 5 and val <= 10:
                                                val = val / 2
                                            elif val > 10:
                                                val = val / 10
                                            if 0 <= val <= 5:
                                                product_data["rating"] = val
                                                break
                                except:
                                    pass
                            
                            # Отзывы - пробуем несколько способов
                            product_data["feedbacks"] = None
                            feedback_selectors = [
                                # Специфичные селекторы для карточек Wildberries
                                "[class*='feedback__count']",
                                "[class*='review__count']",
                                "[class*='feedbacks__count']",
                                "[class*='reviews__count']",
                                "[class*='card-feedback__count']",
                                "[class*='card-review__count']",
                                # Общие селекторы
                                "[class*='review']",
                                "[class*='feedback']",
                                "[class*='отзыв']",
                                "[data-feedback]",
                                "[data-review]",
                                "[data-feedback-count]",
                                "[data-review-count]",
                                "[data-value]",
                                "span[class*='feedback']",
                                "div[class*='feedback']",
                                "span[class*='review']",
                                "div[class*='review']",
                                "[class*='product-card-feedback']"
                            ]
                            
                            for selector in feedback_selectors:
                                try:
                                    reviews_elem = card.find_element(By.CSS_SELECTOR, selector)
                                    # Пробуем разные способы получения количества отзывов (расширенный список)
                                    reviews_text = (reviews_elem.get_attribute("data-feedback") or 
                                                  reviews_elem.get_attribute("data-feedback-count") or
                                                  reviews_elem.get_attribute("data-review") or
                                                  reviews_elem.get_attribute("data-review-count") or
                                                  reviews_elem.get_attribute("data-value") or
                                                  reviews_elem.get_attribute("value") or
                                                  reviews_elem.get_attribute("aria-label") or
                                                  reviews_elem.get_attribute("title") or
                                                  reviews_elem.text or 
                                                  reviews_elem.get_attribute("innerText") or
                                                  reviews_elem.get_attribute("textContent") or "")
                                    
                                    if reviews_text:
                                        # Ищем число в тексте (улучшенные паттерны)
                                        feedback_patterns = [
                                            r'(\d+)\s*отзыв[ов]*',  # "123 отзывов"
                                            r'(\d+)\s*review[s]*',  # "123 reviews"
                                            r'отзыв[ов]*[:\s]*(\d+)',  # "отзывов: 123"
                                            r'review[s]*[:\s]*(\d+)',  # "reviews: 123"
                                            r'(\d+)'  # Просто число
                                        ]
                                        
                                        for pattern in feedback_patterns:
                                            reviews_match = re.search(pattern, str(reviews_text), re.IGNORECASE)
                                            if reviews_match:
                                                val = int(reviews_match.group(1))
                                                if val >= 0:
                                                    product_data["feedbacks"] = val
                                                    break
                                        if product_data["feedbacks"] is not None:
                                            break
                                except:
                                    continue
                            
                            # Дополнительный поиск: ищем отзывы в тексте всей карточки
                            if product_data["feedbacks"] is None:
                                try:
                                    card_text = card.text
                                    feedback_patterns = [
                                        r'(\d+)\s*отзыв[ов]*',
                                        r'(\d+)\s*review[s]*',
                                        r'отзыв[ов]*[:\s]*(\d+)',
                                        r'review[s]*[:\s]*(\d+)'
                                    ]
                                    for pattern in feedback_patterns:
                                        match = re.search(pattern, card_text, re.IGNORECASE)
                                        if match:
                                            val = int(match.group(1))
                                            if val >= 0:
                                                product_data["feedbacks"] = val
                                                break
                                except:
                                    pass
                            
                            product_data["country"] = ""
                            product_data["salePriceU"] = None
                            
                            products.append(product_data)
                        except Exception as e:
                            print(f"    Ошибка при парсинге карточки товара: {e}")
                            import traceback
                            traceback.print_exc()
                            continue
                
                if products:
                    print(f"Найдены товары через парсинг DOM: {len(products)}")
                    if products:
                        print(f"Первый товар из списка (ID): {products[0].get('id', 'нет ID') if isinstance(products[0], dict) else 'не словарь'}")
            
            print(f"Возвращаем {len(products)} товаров из get_products_from_page")
            return products
            
        except (InvalidSessionIdException, WebDriverException) as e:
            print(f"    Ошибка сессии браузера: {e}")
            print("    Попытка переподключения...")
            try:
                self._reconnect_driver()
                # Пробуем еще раз после переподключения
                return self.get_products_from_page(query, page)
            except Exception as retry_error:
                print(f"     Не удалось переподключиться: {retry_error}")
                return []
        except Exception as e:
            print(f"Ошибка при получении товаров: {e}")
            import traceback
            traceback.print_exc()
            return []

    def _find_in_state(self, obj, target_key, max_depth=5, current_depth=0):
        """Рекурсивный поиск значения в структуре state"""
        if current_depth >= max_depth:
            return None
        
        if isinstance(obj, dict):
            if target_key in obj:
                return obj[target_key]
            for value in obj.values():
                result = self._find_in_state(value, target_key, max_depth, current_depth + 1)
                if result is not None:
                    return result
        elif isinstance(obj, list):
            for item in obj:
                result = self._find_in_state(item, target_key, max_depth, current_depth + 1)
                if result is not None:
                    return result
        
            return None
    
    def get_product_details(self, product_id):
        """Получение полной информации о товаре со страницы товара"""
        max_retries = 2
        retry_count = 0
        
        while retry_count < max_retries:
            try:
                # Проверяем валидность сессии перед использованием
                if not self._check_session():
                    print(f"     Сессия потеряна для товара {product_id}, переподключаемся...")
                    self._reconnect_driver()
                    retry_count += 1
                    continue
                
                product_url = f"{self.base_url}/catalog/{product_id}/detail.aspx"
                print(f"  Открываем страницу товара: {product_id}")
                self.driver.get(product_url)
                time.sleep(3)  # Увеличиваем время ожидания
                
                # Ждем загрузки страницы
                try:
                    WebDriverWait(self.driver, 10).until(
                        EC.presence_of_element_located((By.TAG_NAME, "h1"))
                    )
                except:
                    pass
                
                product_data = {}
                
                #  Сбор базовых данных - Ссылка + артикул
                product_data["url"] = self.driver.current_url
                
                try:
                    product_data["article"] = self.driver.current_url.split("/catalog/")[1].split("/")[0]
                except:
                    product_data["article"] = None
                
                # Название - пробуем несколько способов
                product_data["name"] = None
                
                # Способ 1: Из window.__STATE__ (рекурсивный поиск)
                try:
                    state = self.driver.execute_script("return window.__STATE__")
                    if state:
                        # Рекурсивно ищем "name" или "title" в state
                        def find_name_in_state(obj, depth=0):
                            if depth > 10:  # Ограничение глубины
                                return None
                            if isinstance(obj, dict):
                                for key, value in obj.items():
                                    if key.lower() in ["name", "title", "productname", "product_name"]:
                                        if isinstance(value, str) and len(value.strip()) > 3:
                                            return value.strip()
                                    result = find_name_in_state(value, depth + 1)
                                    if result:
                                        return result
                            elif isinstance(obj, list):
                                for item in obj:
                                    result = find_name_in_state(item, depth + 1)
                                    if result:
                                        return result
                            return None
                        
                        found_name = find_name_in_state(state)
                        if found_name:
                            product_data["name"] = found_name
                except Exception as e:
                    pass
                
                # Список слов, которые не должны быть в названии товара (навигация)
                navigation_words = ["главная", "каталог", "корзина", "избранное", "профиль", "вход", "регистрация"]
                
                # Способ 2: Из DOM элементов (расширенный список селекторов)
                if not product_data["name"]:
                    name_selectors = [
                        "h1",
                        "h1[class*='name']",
                        "h1[class*='title']",
                        "[class*='product'] h1",
                        "[class*='product'] [class*='name']",
                        "[class*='product'] [class*='title']",
                        "[class*='title']",
                        ".product-name",
                        ".product__name",
                        ".product-card__name",
                        "[data-product-name]",
                        "h1.product-name",
                        "h1.product__name",
                        "article h1",
                        "main h1",
                        "[itemprop='name']",
                        "meta[property='og:title']"
                    ]
                    
                    for selector in name_selectors:
                        try:
                            if selector.startswith("meta"):
                                name_elem = self.driver.find_element(By.CSS_SELECTOR, selector)
                                name_text = name_elem.get_attribute("content")
                            else:
                                name_elem = self.driver.find_element(By.CSS_SELECTOR, selector)
                                name_text = name_elem.text
                            
                            if name_text:
                                name_text = name_text.strip()
                                # Проверяем, что это не навигационный элемент
                                if (len(name_text) > 3 and 
                                    name_text.lower() not in navigation_words and
                                    not name_text.lower().startswith("главная") and
                                    "wildberries" not in name_text.lower()):
                                    product_data["name"] = name_text
                                    break
                        except:
                            continue
                
                # Способ 3: Из title страницы (последний резерв)
                if not product_data["name"]:
                    try:
                        page_title = self.driver.title
                        if page_title and len(page_title.strip()) > 3:
                            # Убираем " - Wildberries" из конца
                            name_text = page_title.replace(" - Wildberries", "").strip()
                            # Проверяем, что это не навигационный элемент
                            if (name_text.lower() not in navigation_words and
                                not name_text.lower().startswith("главная") and
                                len(name_text) > 3):
                                product_data["name"] = name_text
                    except:
                        pass
                
                #  Цена
                price_el = self.driver.find_elements(By.CSS_SELECTOR, "[class*='price']")
                prices = []
                for el in price_el:
                    txt = el.text
                    m = re.search(r'(\d[\d\s]{2,})\s*₽', txt)
                    if m:
                        prices.append(float(m.group(1).replace(" ", "")))
                product_data["price"] = max(prices) if prices else None
                
                #  Описание - пробуем несколько способов
                product_data["description"] = None
                
                # Способ 1: Из window.__STATE__ (рекурсивный поиск)
                try:
                    state = self.driver.execute_script("return window.__STATE__ || window.__INITIAL_STATE__ || {}")
                    if state:
                        def find_description_in_state(obj, depth=0):
                            if depth > 10:
                                return None
                            if isinstance(obj, dict):
                                for key, value in obj.items():
                                    key_lower = key.lower()
                                    if key_lower in ["description", "desc", "text", "content", "composition", "compositions", 
                                                     "full_description", "product_description", "about", "details"]:
                                        if isinstance(value, str) and len(value.strip()) > 10:
                                            return value.strip()
                                    result = find_description_in_state(value, depth + 1)
                                    if result:
                                        return result
                            elif isinstance(obj, list):
                                for item in obj:
                                    result = find_description_in_state(item, depth + 1)
                                    if result:
                                        return result
                            return None
                        
                        found_desc = find_description_in_state(state)
                        if found_desc:
                            # Убираем HTML теги если есть
                            found_desc = re.sub(r'<[^>]+>', '', found_desc)
                            found_desc = re.sub(r'\s+', ' ', found_desc).strip()
                            if len(found_desc) > 10:
                                product_data["description"] = found_desc
                except Exception as e:
                    pass
                
                # Способ 2: Из DOM элементов (расширенный список селекторов)
                if not product_data["description"]:
                    description_selectors = [
                        "[class*='description']",
                        "[class*='product-description']",
                        "[class*='description-text']",
                        "[class*='product-info'] [class*='description']",
                        "[class*='product-details'] [class*='description']",
                        ".product-description",
                        ".product__description",
                        ".description-text",
                        "[data-description]",
                        "[itemprop='description']",
                        "meta[name='description']",
                        "meta[property='og:description']",
                        "[class*='composition']",
                        "[class*='about']",
                        "[class*='details']",
                        "[class*='product-about']",
                        "section[class*='description']",
                        "div[class*='description']",
                        "p[class*='description']"
                    ]
                    
                    for selector in description_selectors:
                        try:
                            if selector.startswith("meta"):
                                desc_elem = self.driver.find_element(By.CSS_SELECTOR, selector)
                                desc_text = desc_elem.get_attribute("content") or desc_elem.get_attribute("name")
                            else:
                                desc_elem = self.driver.find_element(By.CSS_SELECTOR, selector)
                                desc_text = desc_elem.text
                            
                            if desc_text:
                                desc_text = desc_text.strip()
                                # Убираем HTML теги если есть
                                desc_text = re.sub(r'<[^>]+>', '', desc_text)
                                desc_text = re.sub(r'\s+', ' ', desc_text).strip()
                                # Проверяем, что это не короткий текст и не навигация
                                if (len(desc_text) > 10 and 
                                    desc_text.lower() not in navigation_words and
                                    "wildberries" not in desc_text.lower()):
                                    product_data["description"] = desc_text
                                    break
                        except:
                            continue
                
                # Способ 3: Пробуем найти текст в секциях с описанием товара
                if not product_data["description"]:
                    try:
                        # Ищем секции, которые могут содержать описание
                        sections = self.driver.find_elements(By.CSS_SELECTOR, 
                            "section, div[class*='info'], div[class*='content'], div[class*='text']")
                        for section in sections:
                            try:
                                section_text = section.text.strip()
                                # Проверяем, что это похоже на описание (достаточно длинное и не навигация)
                                if (len(section_text) > 50 and 
                                    len(section_text) < 5000 and
                                    section_text.lower() not in navigation_words and
                                    "wildberries" not in section_text.lower() and
                                    not section_text.lower().startswith("главная")):
                                    # Убираем HTML теги если есть
                                    section_text = re.sub(r'<[^>]+>', '', section_text)
                                    section_text = re.sub(r'\s+', ' ', section_text).strip()
                                    if len(section_text) > 50:
                                        product_data["description"] = section_text
                                        break
                            except:
                                continue
                    except:
                        pass
                
                # Убеждаемся, что описание установлено (пустая строка если не найдено)
                if not product_data["description"]:
                    product_data["description"] = ""
                
                #  Изображения - пробуем несколько способов
                images = []
                
                # Способ 1: Из window.__STATE__ (рекурсивный поиск)
                try:
                    state = self.driver.execute_script("return window.__STATE__ || window.__INITIAL_STATE__ || {}")
                    if state:
                        def find_images_in_state(obj, depth=0):
                            found_images = []
                            if depth > 10:
                                return found_images
                            if isinstance(obj, dict):
                                for key, value in obj.items():
                                    key_lower = key.lower()
                                    if key_lower in ["images", "image", "photos", "photo", "gallery", "media", 
                                                     "mediafiles", "media_files", "pictures", "picture"]:
                                        if isinstance(value, list):
                                            for item in value:
                                                if isinstance(item, str) and ("http" in item or "//" in item):
                                                    found_images.append(item)
                                                elif isinstance(item, dict):
                                                    img_url = (item.get("url") or item.get("src") or 
                                                              item.get("big") or item.get("small") or 
                                                              item.get("medium") or item.get("original") or "")
                                                    if img_url and ("http" in img_url or "//" in img_url):
                                                        found_images.append(img_url)
                                        elif isinstance(value, str) and ("http" in value or "//" in value):
                                            found_images.append(value)
                                    result = find_images_in_state(value, depth + 1)
                                    found_images.extend(result)
                            elif isinstance(obj, list):
                                for item in obj:
                                    result = find_images_in_state(item, depth + 1)
                                    found_images.extend(result)
                            return found_images
                        
                        found_images = find_images_in_state(state)
                        images.extend(found_images)
                except Exception as e:
                    pass
                
                # Способ 2: Из DOM элементов (различные селекторы)
                image_selectors = [
                "img[src*='images.wbstatic.net']",
                "img[src*='wbstatic.net']",
                "img[data-src*='wbstatic.net']",
                "img[data-lazy*='wbstatic.net']",
                "[class*='gallery'] img",
                "[class*='slider'] img",
                "[class*='carousel'] img",
                "[class*='product-image'] img",
                "[class*='product-img'] img",
                "[class*='photo'] img",
                "[class*='picture'] img",
                ".product-gallery img",
                ".product-slider img",
                ".swiper-slide img",
                "[data-image]",
                "[data-src]",
                "img[src*='http']",
                "source[srcset]",
                "source[src]"
                ]
                
                for selector in image_selectors:
                    try:
                        if selector.startswith("source"):
                            sources = self.driver.find_elements(By.CSS_SELECTOR, selector)
                            for source in sources:
                                src = source.get_attribute("srcset") or source.get_attribute("src")
                                if src:
                                    # Извлекаем URL из srcset (может быть несколько через запятую)
                                    urls = [u.strip().split()[0] for u in src.split(",") if u.strip()]
                                    images.extend(urls)
                        else:
                            img_elements = self.driver.find_elements(By.CSS_SELECTOR, selector)
                            for img in img_elements:
                                # Пробуем разные атрибуты
                                src = (img.get_attribute("src") or 
                                      img.get_attribute("data-src") or 
                                      img.get_attribute("data-lazy") or
                                      img.get_attribute("data-original") or
                                      img.get_attribute("data-image") or "")
                                
                                if src:
                                    # Нормализуем URL (добавляем https: если начинается с //)
                                    if src.startswith("//"):
                                        src = "https:" + src
                                    elif src.startswith("/"):
                                        src = "https://www.wildberries.ru" + src
                                    
                                    # Проверяем, что это действительно изображение
                                    if any(ext in src.lower() for ext in [".jpg", ".jpeg", ".png", ".webp", ".gif"]) or "wbstatic.net" in src:
                                        images.append(src)
                    except:
                        continue
                
                # Способ 3: Из data-атрибутов карточки товара
                try:
                    # Ищем элементы с data-атрибутами, содержащими изображения
                    data_elements = self.driver.find_elements(By.CSS_SELECTOR, "[data-images], [data-gallery], [data-photos]")
                    for elem in data_elements:
                        try:
                            data_attr = (elem.get_attribute("data-images") or 
                                        elem.get_attribute("data-gallery") or 
                                        elem.get_attribute("data-photos") or "")
                            if data_attr:
                                # Пробуем распарсить как JSON
                                try:
                                    img_list = json.loads(data_attr)
                                    if isinstance(img_list, list):
                                        images.extend([str(img) for img in img_list if img])
                                except:
                                    # Если не JSON, пробуем разделить по запятой
                                    img_urls = [url.strip() for url in data_attr.split(",") if url.strip()]
                                    images.extend(img_urls)
                        except:
                            continue
                except:
                    pass
                
                # Способ 4: Из meta-тегов (og:image)
                try:
                    og_image = self.driver.find_element(By.CSS_SELECTOR, "meta[property='og:image']")
                    og_src = og_image.get_attribute("content")
                    if og_src:
                        if og_src.startswith("//"):
                            og_src = "https:" + og_src
                        images.append(og_src)
                except:
                    pass
                
                # Очистка и нормализация URL
                cleaned_images = []
                for img_url in images:
                    if img_url:
                        img_url = str(img_url).strip()
                        # Нормализуем URL
                        if img_url.startswith("//"):
                            img_url = "https:" + img_url
                        elif img_url.startswith("/"):
                            img_url = "https://www.wildberries.ru" + img_url
                        
                        # Проверяем, что это валидный URL изображения
                        if ("http" in img_url or "//" in img_url) and img_url not in cleaned_images:
                            cleaned_images.append(img_url)
                
                # Сохраняем изображения через запятую
                if cleaned_images:
                    product_data["images"] = ", ".join(cleaned_images[:20])  # Максимум 20 изображений
                else:
                    product_data["images"] = ""  # Пустая строка если изображения не найдены
                
                #  Характеристики - пробуем несколько способов
                characteristics = []
                
                # Ждем загрузки характеристик на странице и скроллим для загрузки динамического контента
                try:
                    WebDriverWait(self.driver, 5).until(
                        EC.presence_of_element_located((By.TAG_NAME, "body"))
                    )
                    # Скроллим страницу вниз для загрузки характеристик
                    self.driver.execute_script("window.scrollTo(0, document.body.scrollHeight/2);")
                    time.sleep(1)
                    self.driver.execute_script("window.scrollTo(0, document.body.scrollHeight);")
                    time.sleep(2)  # Дополнительное ожидание для загрузки динамического контента
                    # Возвращаемся наверх
                    self.driver.execute_script("window.scrollTo(0, 0);")
                    time.sleep(1)
                except:
                    pass
                
                # Способ 1: Из window.__STATE__ (рекурсивный поиск)
                try:
                    state = self.driver.execute_script("return window.__STATE__ || window.__INITIAL_STATE__ || window.__WB_DATA__ || {}")
                    if state:
                        def find_characteristics_in_state(obj, depth=0):
                            found_chars = []
                            if depth > 10:
                                return found_chars
                            if isinstance(obj, dict):
                                for key, value in obj.items():
                                    key_lower = key.lower()
                                    if key_lower in ["options", "characteristics", "params", "properties", 
                                                    "specs", "specifications", "attributes", "features"]:
                                        if isinstance(value, list):
                                            for item in value:
                                                if isinstance(item, dict):
                                                    char_name = (item.get("name") or item.get("title") or 
                                                                item.get("key") or item.get("label") or "")
                                                    char_value = (item.get("value") or item.get("text") or 
                                                                 item.get("val") or item.get("content") or "")
                                                    if char_name and char_value:
                                                        found_chars.append({
                                                            "name": str(char_name).strip(),
                                                            "value": str(char_value).strip()
                                                        })
                                                elif isinstance(item, (list, tuple)) and len(item) >= 2:
                                                    found_chars.append({
                                                        "name": str(item[0]).strip(),
                                                        "value": str(item[1]).strip()
                                                    })
                                    result = find_characteristics_in_state(value, depth + 1)
                                    found_chars.extend(result)
                            elif isinstance(obj, list):
                                for item in obj:
                                    result = find_characteristics_in_state(item, depth + 1)
                                    found_chars.extend(result)
                            return found_chars
                        
                        found_chars = find_characteristics_in_state(state)
                        if found_chars:
                            characteristics.extend(found_chars)
                            print(f"    Найдено характеристик в __STATE__: {len(found_chars)}")
                except Exception as e:
                    pass
                
                # Способ 2: Из DOM элементов (dl/dt/dd структура)
                try:
                    rows = self.driver.find_elements(By.TAG_NAME, "dl")
                    dl_count = 0
                    for row in rows:
                        try:
                            name = row.find_element(By.TAG_NAME, "dt").text.strip()
                            value = row.find_element(By.TAG_NAME, "dd").text.strip()
                            if name and value:
                                # Проверяем на дубликаты
                                is_duplicate = False
                                for existing in characteristics:
                                    if existing["name"].lower() == name.lower():
                                        is_duplicate = True
                                        break
                                
                                if not is_duplicate:
                                    characteristics.append({
                                        "name": name,
                                        "value": value
                                    })
                                    dl_count += 1
                        except:
                            pass
                    if dl_count > 0:
                        print(f"    Найдено характеристик в dl/dt/dd: {dl_count}")
                except:
                    pass
            
                # Способ 3: Из различных селекторов характеристик (специфичные для Wildberries)
                char_selectors = [
                    ".product-params__item",
                    ".product-params dt",
                    ".product-params dd",
                    "[class*='product-params']",
                    "[class*='characteristic']",
                    "[class*='property']",
                    "[class*='param']",
                    "[class*='spec']",
                    "[class*='feature']",
                    "[class*='option']",
                    "[class*='attribute']",
                    "[data-char]",
                    "[data-property]",
                    "[data-param]",
                    ".characteristics-item",
                    ".params-item",
                    ".property-item",
                    ".spec-item",
                    "[class*='wb-product-params']",
                    "[class*='product-card-params']"
                ]
                
                selector_count = 0
                for selector in char_selectors:
                    try:
                        char_elements = self.driver.find_elements(By.CSS_SELECTOR, selector)
                        for elem in char_elements:
                            try:
                                # Пробуем найти название и значение в разных вариантах
                                name = None
                                value = None
                                
                                # Вариант 1: dt/dd структура
                                try:
                                    name_elem = elem.find_element(By.CSS_SELECTOR, "dt, .name, .label, .title, [class*='name'], [class*='label']")
                                    value_elem = elem.find_element(By.CSS_SELECTOR, "dd, .value, .text, [class*='value'], [class*='text']")
                                    name = name_elem.text.strip()
                                    value = value_elem.text.strip()
                                except:
                                    # Вариант 2: Разделитель ":" в тексте
                                    try:
                                        full_text = elem.text.strip()
                                        if ":" in full_text:
                                            parts = full_text.split(":", 1)
                                            if len(parts) == 2:
                                                name = parts[0].strip()
                                                value = parts[1].strip()
                                    except:
                                        pass
                                
                                # Вариант 3: data-атрибуты
                                if not name or not value:
                                    name = (elem.get_attribute("data-name") or 
                                           elem.get_attribute("data-label") or 
                                           elem.get_attribute("data-title") or "")
                                    value = (elem.get_attribute("data-value") or 
                                            elem.get_attribute("data-text") or "")
                                
                                if name and value and len(name) > 0 and len(value) > 0:
                                    # Проверяем, что это не дубликат
                                    is_duplicate = False
                                    for existing in characteristics:
                                        if existing["name"].lower() == name.lower():
                                            is_duplicate = True
                                            break
                                    
                                    if not is_duplicate:
                                        characteristics.append({
                                            "name": name,
                                            "value": value
                                        })
                                        selector_count += 1
                            except:
                                continue
                    except:
                        continue
                if selector_count > 0:
                    print(f"    Найдено характеристик через селекторы: {selector_count}")
                
                # Способ 4: Из таблиц характеристик
                try:
                    tables = self.driver.find_elements(By.CSS_SELECTOR, "table[class*='char'], table[class*='param'], table[class*='spec']")
                    for table in tables:
                        try:
                            rows = table.find_elements(By.TAG_NAME, "tr")
                            for row in rows:
                                try:
                                    cells = row.find_elements(By.TAG_NAME, "td")
                                    if len(cells) >= 2:
                                        name = cells[0].text.strip()
                                        value = cells[1].text.strip()
                                        if name and value:
                                            # Проверяем на дубликаты
                                            is_duplicate = False
                                            for existing in characteristics:
                                                if existing["name"].lower() == name.lower():
                                                    is_duplicate = True
                                                    break
                                            
                                            if not is_duplicate:
                                                characteristics.append({
                                                    "name": name,
                                                    "value": value
                                                })
                                except:
                                    continue
                        except:
                            continue
                except:
                    pass
            
                # Способ 5: Из списков (ul/li с характеристиками)
                try:
                    lists = self.driver.find_elements(By.CSS_SELECTOR, "ul[class*='char'], ul[class*='param'], ul[class*='spec'], ol[class*='char']")
                    for list_elem in lists:
                        try:
                            items = list_elem.find_elements(By.TAG_NAME, "li")
                            for item in items:
                                try:
                                    text = item.text.strip()
                                    if ":" in text:
                                        parts = text.split(":", 1)
                                        if len(parts) == 2:
                                            name = parts[0].strip()
                                            value = parts[1].strip()
                                            if name and value:
                                                # Проверяем на дубликаты
                                                is_duplicate = False
                                                for existing in characteristics:
                                                    if existing["name"].lower() == name.lower():
                                                        is_duplicate = True
                                                        break
                                                
                                                if not is_duplicate:
                                                    characteristics.append({
                                                        "name": name,
                                                        "value": value
                                                    })
                                except:
                                    continue
                        except:
                            continue
                except:
                    pass
            
                # Способ 6: Поиск элементов с двоеточием (формат "Название: Значение")
                try:
                    # Ищем все элементы, которые могут содержать характеристики
                    potential_chars = self.driver.find_elements(By.CSS_SELECTOR, 
                        "div, span, p, li, td, dd")
                    colon_count = 0
                    for elem in potential_chars:
                        try:
                            text = elem.text.strip()
                            # Проверяем, что текст содержит двоеточие и похож на характеристику
                            if ":" in text and len(text) > 5 and len(text) < 200:
                                parts = text.split(":", 1)
                                if len(parts) == 2:
                                    name = parts[0].strip()
                                    value = parts[1].strip()
                                    # Проверяем, что это похоже на характеристику
                                    if (name and value and 
                                        len(name) > 1 and len(name) < 100 and
                                        len(value) > 0 and len(value) < 200 and
                                        not name.lower().startswith("http") and
                                        ":" not in value[:20]):  # Избегаем вложенных двоеточий
                                        
                                        # Проверяем на дубликаты
                                        is_duplicate = False
                                        for existing in characteristics:
                                            if existing["name"].lower() == name.lower():
                                                is_duplicate = True
                                                break
                                        
                                        if not is_duplicate:
                                            characteristics.append({
                                                "name": name,
                                                "value": value
                                            })
                                            colon_count += 1
                                            if colon_count >= 50:  # Ограничиваем количество
                                                break
                        except:
                            continue
                    if colon_count > 0:
                        print(f"    Найдено характеристик через двоеточие: {colon_count}")
                except:
                    pass
            
                # Удаляем дубликаты по названию (оставляем первое вхождение)
                unique_characteristics = []
                seen_names = set()
                for char in characteristics:
                    name_lower = char["name"].lower().strip()
                    if name_lower and name_lower not in seen_names:
                        seen_names.add(name_lower)
                        unique_characteristics.append(char)
                
                # Сохраняем характеристики в формате JSON
                if unique_characteristics:
                    product_data["characteristics"] = json.dumps(unique_characteristics, ensure_ascii=False)
                    print(f"    Всего уникальных характеристик: {len(unique_characteristics)}")
                else:
                    product_data["characteristics"] = ""
                    print(f"    Характеристики не найдены")
                
                # Извлечение страны производства - пробуем несколько способов
                product_data["country"] = None
                
                # Способ 1: Из характеристик
                for item in unique_characteristics:
                    char_name = item["name"].lower()
                char_value = item.get("value", "").strip()
                if char_value:
                    # Различные варианты названия характеристики
                    if (("страна" in char_name and "производства" in char_name) or 
                        ("страна" in char_name and "изготовления" in char_name) or
                        ("страна" in char_name and "происхождения" in char_name) or
                        char_name == "страна производства" or 
                        char_name == "страна изготовления" or
                        char_name == "страна" or
                        "country" in char_name.lower() or
                        "страна-производитель" in char_name or
                        "производитель" in char_name and "страна" in char_name):
                        product_data["country"] = char_value
                        print(f"    Страна найдена в характеристиках: {char_value}")
                        break
                
                # Способ 2: Из window.__STATE__ (рекурсивный поиск)
                if not product_data["country"]:
                    try:
                        state = self.driver.execute_script("return window.__STATE__ || window.__INITIAL_STATE__ || window.__WB_DATA__ || {}")
                        if state:
                            def find_country_in_state(obj, depth=0):
                                if depth > 10:
                                    return None
                                if isinstance(obj, dict):
                                    for key, value in obj.items():
                                        key_lower = key.lower()
                                        if key_lower in ["country", "countryproduction", "manufacturecountry", 
                                                         "countryoforigin", "origin", "производитель", "страна"]:
                                            if isinstance(value, str) and value.strip():
                                                return value.strip()
                                            elif isinstance(value, dict):
                                                # Может быть вложенный объект
                                                country_name = value.get("name") or value.get("title") or value.get("value")
                                                if country_name:
                                                    return str(country_name).strip()
                                        result = find_country_in_state(value, depth + 1)
                                        if result:
                                            return result
                                elif isinstance(obj, list):
                                    for item in obj:
                                        result = find_country_in_state(item, depth + 1)
                                        if result:
                                            return result
                                return None
                            
                            found_country = find_country_in_state(state)
                            if found_country:
                                product_data["country"] = found_country
                                print(f"    Страна найдена в __STATE__: {found_country}")
                    except Exception as e:
                        pass
                
                # Способ 3: Из DOM элементов (различные селекторы)
                if not product_data["country"]:
                    country_selectors = [
                    "[class*='country']",
                    "[data-country]",
                    "[itemprop='countryOfOrigin']",
                    "[class*='country-production']",
                    "[class*='manufacture-country']",
                    "[class*='origin']",
                    ".country",
                    ".country-production",
                    ".manufacture-country"
                    ]
                    
                    for selector in country_selectors:
                        try:
                            country_elem = self.driver.find_element(By.CSS_SELECTOR, selector)
                            country_text = (country_elem.get_attribute("data-country") or 
                                          country_elem.get_attribute("title") or
                                          country_elem.text or "").strip()
                            if country_text and len(country_text) > 1 and len(country_text) < 100:
                                product_data["country"] = country_text
                                print(f"    Страна найдена через селектор '{selector}': {country_text}")
                                break
                        except:
                            continue
                
                # Способ 4: Из текста страницы (поиск паттернов)
                if not product_data["country"]:
                    try:
                        page_text = self.driver.page_source
                        # Паттерны для поиска страны
                        country_patterns = [
                            r'страна\s+производства[:\s]+([А-Яа-яЁёA-Za-z\s]+)',
                            r'страна\s+изготовления[:\s]+([А-Яа-яЁёA-Za-z\s]+)',
                            r'country[:\s]+([А-Яа-яЁёA-Za-z\s]+)',
                            r'"country":\s*"([^"]+)"',
                            r'"countryOfOrigin":\s*"([^"]+)"',
                            r'data-country=["\']([^"\']+)["\']'
                        ]
                        
                        for pattern in country_patterns:
                            matches = re.findall(pattern, page_text, re.IGNORECASE)
                            if matches:
                                country_text = matches[0].strip()
                                # Очищаем от лишних символов
                                country_text = re.sub(r'[<>"\']', '', country_text).strip()
                                if country_text and len(country_text) > 1 and len(country_text) < 100:
                                    product_data["country"] = country_text
                                    print(f"    Страна найдена в тексте страницы: {country_text}")
                                    break
                    except:
                        pass
            
                # Способ 5: Поиск в видимом тексте страницы
                if not product_data["country"]:
                    try:
                        visible_text = self.driver.find_element(By.TAG_NAME, "body").text
                        # Ищем паттерны в видимом тексте
                        country_patterns_visible = [
                            r'страна\s+производства[:\s]+([А-Яа-яЁё\s]+)',
                            r'страна\s+изготовления[:\s]+([А-Яа-яЁё\s]+)',
                            r'производитель[:\s]+([А-Яа-яЁё\s]+)',
                        ]
                        
                        for pattern in country_patterns_visible:
                            matches = re.findall(pattern, visible_text, re.IGNORECASE)
                            if matches:
                                country_text = matches[0].strip()
                                # Фильтруем слишком длинные или короткие значения
                                if country_text and 2 <= len(country_text) <= 50:
                                    # Проверяем, что это похоже на название страны
                                    if any(word in country_text.lower() for word in 
                                          ['россия', 'китай', 'турция', 'беларусь', 'казахстан', 
                                           'германия', 'италия', 'франция', 'испания', 'польша']):
                                        product_data["country"] = country_text
                                        print(f"    Страна найдена в видимом тексте: {country_text}")
                                        break
                    except:
                        pass
                
                # Способ 6: Из мета-тегов
                if not product_data["country"]:
                    try:
                        meta_country = self.driver.find_element(By.CSS_SELECTOR, 
                            "meta[property='product:country'], meta[name='country']")
                        country_text = meta_country.get_attribute("content")
                        if country_text:
                            product_data["country"] = country_text.strip()
                            print(f"    Страна найдена в мета-тегах: {country_text}")
                    except:
                        pass
            
                # Отладочный вывод
                if product_data["country"]:
                    print(f"     Страна производства: {product_data['country']}")
                else:
                    print(f"     Страна производства не найдена")
                
                #  Селлер - пробуем несколько способов
                product_data["seller_name"] = None
                product_data["seller_url"] = None
                
                # Ждем загрузки динамического контента для селлера
                try:
                    time.sleep(1)
                    # Скроллим к области с селлером 
                    self.driver.execute_script("window.scrollTo(0, 600);")
                    time.sleep(1.5)
                    self.driver.execute_script("window.scrollTo(0, 0);")
                    time.sleep(1)
                except:
                    pass
                
                # Способ 1: Из window.__STATE__ и window.__WB_DATA__ (рекурсивный поиск)
                for attempt in range(2):
                    try:
                        state = self.driver.execute_script("""
                            return window.__STATE__ || window.__INITIAL_STATE__ || 
                                   window.__WB_DATA__ || window.wbData || window.data || 
                                   (window.__NEXT_DATA__ && window.__NEXT_DATA__.props && window.__NEXT_DATA__.props.pageProps) || {};
                        """)
                        if state:
                            def find_seller_in_state(obj, depth=0, path=""):
                                if depth > 15:
                                    return None, None
                                
                                seller_name = None
                                seller_url = None
                                
                                if isinstance(obj, dict):
                                    # Проверяем приоритетные пути
                                    priority_paths = [
                                        ("product", "seller", "name"),
                                        ("product", "sellerName"),
                                        ("product", "seller_name"),
                                        ("product", "brand", "name"),  # Иногда селлер = бренд
                                        ("data", "product", "seller", "name"),
                                        ("productData", "seller", "name"),
                                        ("card", "seller", "name"),
                                        ("seller", "name"),
                                        ("sellerName"),
                                        ("seller_name"),
                                    ]
                                    
                                    # Проверяем приоритетные пути
                                    for path_parts in priority_paths:
                                        current = obj
                                        found = True
                                        for part in path_parts:
                                            if isinstance(current, dict) and part in current:
                                                current = current[part]
                                            else:
                                                found = False
                                                break
                                        if found and current is not None:
                                            if isinstance(current, str) and current.strip():
                                                seller_name = current.strip()
                                                break
                                    
                                    # Также ищем URL селлера
                                    seller_url_paths = [
                                        ("product", "seller", "url"),
                                        ("product", "sellerUrl"),
                                        ("product", "seller_url"),
                                        ("seller", "url"),
                                        ("sellerUrl"),
                                        ("seller_url"),
                                    ]
                                    
                                    for path_parts in seller_url_paths:
                                        current = obj
                                        found = True
                                        for part in path_parts:
                                            if isinstance(current, dict) and part in current:
                                                current = current[part]
                                            else:
                                                found = False
                                                break
                                        if found and current is not None:
                                            if isinstance(current, str) and current.strip():
                                                seller_url = current.strip()
                                                break
                                    
                                    # Рекурсивный поиск по всем ключам
                                    for key, value in obj.items():
                                        key_lower = key.lower()
                                        if key_lower in ["seller", "sellername", "seller_name", "продавец", "селлера"]:
                                            if isinstance(value, dict):
                                                # Если значение - словарь, ищем внутри него
                                                if "name" in value:
                                                    seller_name = str(value["name"]).strip()
                                                elif isinstance(value, str):
                                                    seller_name = value.strip()
                                            elif isinstance(value, str) and value.strip():
                                                seller_name = value.strip()
                                        
                                        if key_lower in ["sellerurl", "seller_url", "url"] and isinstance(value, str):
                                            if "/seller/" in value.lower():
                                                seller_url = value.strip()
                                        
                                        if seller_name is None or seller_url is None:
                                            nested_name, nested_url = find_seller_in_state(value, depth + 1, path + "." + key)
                                            if nested_name:
                                                seller_name = nested_name
                                            if nested_url:
                                                seller_url = nested_url
                                elif isinstance(obj, list):
                                    for idx, item in enumerate(obj):
                                        nested_name, nested_url = find_seller_in_state(item, depth + 1, path + f"[{idx}]")
                                        if nested_name:
                                            seller_name = nested_name
                                        if nested_url:
                                            seller_url = nested_url
                                
                                return seller_name, seller_url
                            
                            found_name, found_url = find_seller_in_state(state)
                            if found_name:
                                product_data["seller_name"] = found_name
                                print(f"    Название селлера найдено в __STATE__ (попытка {attempt+1}): {found_name}")
                            if found_url:
                                product_data["seller_url"] = found_url
                                print(f"    Ссылка на селлера найдена в __STATE__ (попытка {attempt+1}): {found_url}")
                            
                            if product_data["seller_name"] is not None:
                                break
                        if product_data["seller_name"] is not None:
                            break
                        if attempt == 0:
                            time.sleep(1.5)
                    except Exception as e:
                        if attempt == 0:
                            time.sleep(1.5)
                
                # Способ 2: Из DOM элементов (различные селекторы)
                if product_data["seller_name"] is None:
                    seller_selectors = [
                        # Специфичные селекторы для Wildberries
                        "[class*='seller__name']",
                        "[class*='seller-name']",
                        "[class*='product-seller']",
                        "[class*='product-seller__name']",
                        "[class*='wb-seller']",
                        "[class*='card-seller']",
                        "[class*='brand-seller']",
                        # Общие селекторы
                        "[class*='seller']",
                        "[data-seller]",
                        "[data-seller-name]",
                        "[itemprop='seller']",
                        "a[href*='/seller/']",
                        "span[class*='seller']",
                        "div[class*='seller']",
                        "[aria-label*='продавец']",
                        "[aria-label*='seller']",
                        "[title*='продавец']",
                        "[title*='seller']",
                        # Дополнительные селекторы
                        "[class*='vendor']",
                        "[class*='merchant']",
                        "[class*='store']",
                    ]
                    
                    for selector in seller_selectors:
                        try:
                            seller_elem = self.driver.find_element(By.CSS_SELECTOR, selector)
                            # Пробуем разные способы получения названия селлера
                            seller_text = (seller_elem.get_attribute("data-seller") or 
                                         seller_elem.get_attribute("data-seller-name") or
                                         seller_elem.get_attribute("aria-label") or 
                                         seller_elem.get_attribute("title") or
                                         seller_elem.text or 
                                         seller_elem.get_attribute("innerText") or
                                         seller_elem.get_attribute("textContent") or "")
                            
                            if seller_text:
                                seller_text = seller_text.strip()
                                # Проверяем, что это не пустая строка и не слишком длинная
                                if seller_text and len(seller_text) > 1 and len(seller_text) < 200:
                                    # Исключаем явно неправильные значения
                                    if seller_text.lower() not in ["продавец", "seller", "селлера", "продавца", ""]:
                                        product_data["seller_name"] = seller_text
                                        print(f"    Название селлера найдено через селектор '{selector}': {seller_text}")
                                        break
                        except:
                            continue
                
                # Способ 3: Из ссылки на селлера (извлекаем название из текста ссылки)
                if product_data["seller_name"] is None:
                    try:
                        seller_links = self.driver.find_elements(By.CSS_SELECTOR, "a[href*='/seller/']")
                        for link in seller_links:
                            try:
                                link_text = link.text.strip()
                                if link_text and len(link_text) > 1 and len(link_text) < 200:
                                    if link_text.lower() not in ["продавец", "seller", "селлера", "продавца", ""]:
                                        product_data["seller_name"] = link_text
                                        product_data["seller_url"] = link.get_attribute("href")
                                        print(f"    Название селлера найдено из ссылки: {link_text}")
                                        break
                            except:
                                continue
                    except:
                        pass
                
                # Способ 4: Поиск в тексте страницы
                if product_data["seller_name"] is None:
                    try:
                        page_text = self.driver.page_source
                        # Паттерны для поиска селлера
                        seller_patterns = [
                            r'"sellerName":\s*"([^"]+)"',
                            r'"seller_name":\s*"([^"]+)"',
                            r'"seller":\s*{\s*"name":\s*"([^"]+)"',
                            r'data-seller=["\']([^"\']+)["\']',
                            r'data-seller-name=["\']([^"\']+)["\']',
                            r'sellerName["\']?\s*[:=]\s*["\']([^"\']+)["\']',
                            r'seller_name["\']?\s*[:=]\s*["\']([^"\']+)["\']',
                        ]
                        
                        for pattern in seller_patterns:
                            matches = re.findall(pattern, page_text, re.IGNORECASE)
                            if matches:
                                seller_text = matches[0].strip()
                                if seller_text and len(seller_text) > 1 and len(seller_text) < 200:
                                    if seller_text.lower() not in ["продавец", "seller", "селлера", "продавца", ""]:
                                        product_data["seller_name"] = seller_text
                                        print(f"    Название селлера найдено в тексте страницы: {seller_text}")
                                        break
                    except:
                        pass
                
                # Способ 5: Поиск через JavaScript выполнение
                if product_data["seller_name"] is None:
                    try:
                        seller_js = self.driver.execute_script("""
                            var sellerName = null;
                            var sellerUrl = null;
                            
                            function findSeller(obj, depth) {
                                if (depth > 15 || typeof obj !== 'object' || obj === null) return {name: null, url: null};
                                
                                var result = {name: null, url: null};
                                
                                // Проверяем приоритетные пути
                                if (obj.product && obj.product.seller) {
                                    if (obj.product.seller.name) {
                                        result.name = String(obj.product.seller.name).trim();
                                    }
                                    if (obj.product.seller.url) {
                                        result.url = String(obj.product.seller.url).trim();
                                    }
                                }
                                if (obj.product && obj.product.sellerName) {
                                    result.name = String(obj.product.sellerName).trim();
                                }
                                if (obj.data && obj.data.product && obj.data.product.seller && obj.data.product.seller.name) {
                                    result.name = String(obj.data.product.seller.name).trim();
                                }
                                if (obj.productData && obj.productData.seller && obj.productData.seller.name) {
                                    result.name = String(obj.productData.seller.name).trim();
                                }
                                
                                // Рекурсивный поиск
                                for (var key in obj) {
                                    if (obj.hasOwnProperty(key)) {
                                        var keyLower = key.toLowerCase();
                                        if ((keyLower.includes('seller') || keyLower.includes('продавец')) && 
                                            typeof obj[key] === 'object' && obj[key] !== null) {
                                            if (obj[key].name) {
                                                result.name = String(obj[key].name).trim();
                                            }
                                            if (obj[key].url && obj[key].url.includes('/seller/')) {
                                                result.url = String(obj[key].url).trim();
                                            }
                                        }
                                        if (typeof obj[key] === 'object') {
                                            var nested = findSeller(obj[key], depth + 1);
                                            if (nested.name) result.name = nested.name;
                                            if (nested.url) result.url = nested.url;
                                        }
                                    }
                                }
                                return result;
                            }
                            
                            // Из window.__STATE__
                            if (window.__STATE__) {
                                var result = findSeller(window.__STATE__, 0);
                                sellerName = result.name;
                                sellerUrl = result.url;
                            }
                            
                            // Из window.__WB_DATA__
                            if (sellerName === null && window.__WB_DATA__) {
                                var result = findSeller(window.__WB_DATA__, 0);
                                sellerName = result.name;
                                sellerUrl = result.url;
                            }
                            
                            // Из window.__INITIAL_STATE__
                            if (sellerName === null && window.__INITIAL_STATE__) {
                                var result = findSeller(window.__INITIAL_STATE__, 0);
                                sellerName = result.name;
                                sellerUrl = result.url;
                            }
                            
                            // Из window.__NEXT_DATA__
                            if (sellerName === null && window.__NEXT_DATA__ && window.__NEXT_DATA__.props && window.__NEXT_DATA__.props.pageProps) {
                                var result = findSeller(window.__NEXT_DATA__.props.pageProps, 0);
                                sellerName = result.name;
                                sellerUrl = result.url;
                            }
                            
                            // Пробуем найти в DOM через querySelector
                            if (sellerName === null) {
                                var sellerElems = document.querySelectorAll('[class*="seller"], a[href*="/seller/"]');
                                for (var i = 0; i < sellerElems.length; i++) {
                                    var elem = sellerElems[i];
                                    var text = elem.textContent || elem.innerText || '';
                                    text = text.trim();
                                    if (text && text.length > 1 && text.length < 200 && 
                                        !text.toLowerCase().match(/^(продавец|seller|селлера|продавца)$/)) {
                                        sellerName = text;
                                        if (elem.tagName === 'A' && elem.href) {
                                            sellerUrl = elem.href;
                                        }
                                        break;
                                    }
                                }
                            }
                            
                            return {name: sellerName, url: sellerUrl};
                        """)
                        if seller_js and isinstance(seller_js, dict):
                            if seller_js.get("name"):
                                product_data["seller_name"] = seller_js["name"]
                                print(f"    Название селлера найдено через JavaScript: {seller_js['name']}")
                            if seller_js.get("url"):
                                product_data["seller_url"] = seller_js["url"]
                                print(f"    Ссылка на селлера найдена через JavaScript: {seller_js['url']}")
                    except:
                        pass
                
                # Способ 6: Поиск в видимом тексте страницы
                if product_data["seller_name"] is None:
                    try:
                        visible_text = self.driver.find_element(By.TAG_NAME, "body").text
                        # Ищем паттерны типа "Продавец: Название", "Seller: Name"
                        seller_patterns = [
                            r'продавец[:\s]+([А-Яа-яЁёA-Za-z0-9\s\-\.]+)',
                            r'seller[:\s]+([A-Za-z0-9\s\-\.]+)',
                            r'селлера[:\s]+([А-Яа-яЁёA-Za-z0-9\s\-\.]+)',
                        ]
                        
                        for pattern in seller_patterns:
                            matches = re.findall(pattern, visible_text, re.IGNORECASE)
                            if matches:
                                seller_text = matches[0].strip()
                                # Фильтруем слишком длинные или короткие значения
                                if seller_text and 2 <= len(seller_text) <= 100:
                                    if seller_text.lower() not in ["продавец", "seller", "селлера", "продавца", ""]:
                                        product_data["seller_name"] = seller_text
                                        print(f"    Название селлера найдено в видимом тексте страницы: {seller_text}")
                                        break
                    except:
                        pass
                
                # Если не нашли название, но нашли ссылку, пробуем извлечь название из URL
                if product_data["seller_name"] is None and product_data["seller_url"]:
                    try:
                        # Извлекаем название из URL типа /seller/12345/name
                        url_match = re.search(r'/seller/\d+/([^/]+)', product_data["seller_url"])
                        if url_match:
                            seller_name_from_url = urllib.parse.unquote(url_match.group(1)).replace('-', ' ').strip()
                            if seller_name_from_url and len(seller_name_from_url) > 1:
                                product_data["seller_name"] = seller_name_from_url
                                print(f"    Название селлера извлечено из URL: {seller_name_from_url}")
                    except:
                        pass
                
                # Если все еще не нашли ссылку на селлера, пробуем найти ее отдельно
                if product_data["seller_url"] is None:
                    try:
                        seller_links = self.driver.find_elements(By.CSS_SELECTOR, "a[href*='/seller/']")
                        for link in seller_links:
                            href = link.get_attribute("href")
                            if href:
                                product_data["seller_url"] = href
                                print(f"    Ссылка на селлера найдена: {href}")
                                break
                    except:
                        pass
                
                # Убеждаемся, что данные селлера установлены (None если не найдены)
                if product_data.get("seller_name") is None:
                    product_data["seller_name"] = None
                if product_data.get("seller_url") is None:
                    product_data["seller_url"] = None
                
                # Отладочный вывод
                if product_data["seller_name"]:
                    print(f"     Название селлера найдено: {product_data['seller_name']}")
                else:
                    print(f"     Название селлера не найдено для товара {product_id}")
                if product_data["seller_url"]:
                    print(f"     Ссылка на селлера найдена: {product_data['seller_url']}")
                else:
                    print(f"     Ссылка на селлера не найдена для товара {product_id}")
                
                #  Размеры - пробуем несколько способов
                product_data["sizes"] = None
                raw_sizes = []
                
                # Ждем загрузки динамического контента для размеров
                try:
                    time.sleep(1)
                    # Скроллим к области с размерами 
                    self.driver.execute_script("window.scrollTo(0, 400);")
                    time.sleep(1.5)
                    self.driver.execute_script("window.scrollTo(0, 0);")
                    time.sleep(1)
                except:
                    pass
                
                # Способ 1: Из window.__STATE__ и window.__WB_DATA__ (рекурсивный поиск)
                try:
                    state = self.driver.execute_script("""
                        return window.__STATE__ || window.__INITIAL_STATE__ || 
                               window.__WB_DATA__ || window.wbData || window.data || 
                               (window.__NEXT_DATA__ && window.__NEXT_DATA__.props && window.__NEXT_DATA__.props.pageProps) || {};
                    """)
                    if state:
                        def find_sizes_in_state(obj, depth=0, path=""):
                            if depth > 15:
                                return []
                            sizes_list = []
                            
                            if isinstance(obj, dict):
                                # Проверяем приоритетные пути
                                priority_paths = [
                                    ("product", "sizes"),
                                    ("product", "sizeList"),
                                    ("product", "availableSizes"),
                                    ("data", "product", "sizes"),
                                    ("productData", "sizes"),
                                    ("card", "sizes"),
                                    ("sizes"),
                                    ("sizeList"),
                                    ("availableSizes"),
                                ]
                                
                                # Проверяем приоритетные пути
                                for path_parts in priority_paths:
                                    current = obj
                                    found = True
                                    for part in path_parts:
                                        if isinstance(current, dict) and part in current:
                                            current = current[part]
                                        else:
                                            found = False
                                            break
                                    if found and current is not None:
                                        if isinstance(current, list):
                                            sizes_list.extend([str(s).strip() for s in current if s])
                                        elif isinstance(current, str):
                                            # Если строка, пробуем разбить по запятым или другим разделителям
                                            parts = re.split(r'[,;|]', current)
                                            sizes_list.extend([p.strip() for p in parts if p.strip()])
                                
                                # Рекурсивный поиск по всем ключам
                                for key, value in obj.items():
                                    key_lower = key.lower()
                                    if key_lower in ["sizes", "sizelist", "availablesizes", "size", "размер", "размеры"]:
                                        if isinstance(value, list):
                                            sizes_list.extend([str(s).strip() for s in value if s])
                                        elif isinstance(value, str):
                                            parts = re.split(r'[,;|]', value)
                                            sizes_list.extend([p.strip() for p in parts if p.strip()])
                                    result = find_sizes_in_state(value, depth + 1, path + "." + key)
                                    if result:
                                        sizes_list.extend(result)
                            elif isinstance(obj, list):
                                for idx, item in enumerate(obj):
                                    result = find_sizes_in_state(item, depth + 1, path + f"[{idx}]")
                                    if result:
                                        sizes_list.extend(result)
                            
                            return sizes_list
                        
                        found_sizes = find_sizes_in_state(state)
                        if found_sizes:
                            raw_sizes.extend(found_sizes)
                except Exception as e:
                    pass
                
                # Способ 2: Из DOM элементов (различные селекторы)
                size_selectors = [
                    # Специфичные селекторы для Wildberries
                    "[class*='size__item']",
                    "[class*='size-item']",
                    "[class*='product-size']",
                    "[class*='product-size__item']",
                    "[class*='sizes__item']",
                    "[class*='size-list__item']",
                    "[class*='wb-size']",
                    "[class*='card-size']",
                    # Общие селекторы
                    "[class*='size']",
                    "[data-size]",
                    "[data-value]",
                    "[class*='option']",
                    "button[class*='size']",
                    "span[class*='size']",
                    "div[class*='size']",
                    "[aria-label*='размер']",
                    "[aria-label*='size']",
                    "[title*='размер']",
                    "[title*='size']",
                ]
                
                for selector in size_selectors:
                    try:
                        size_elements = self.driver.find_elements(By.CSS_SELECTOR, selector)
                        for size_elem in size_elements:
                            try:
                                # Пробуем разные способы получения размера
                                size_text = (size_elem.get_attribute("data-size") or 
                                           size_elem.get_attribute("data-value") or
                                           size_elem.get_attribute("value") or
                                           size_elem.get_attribute("aria-label") or 
                                           size_elem.get_attribute("title") or
                                           size_elem.text or 
                                           size_elem.get_attribute("innerText") or
                                           size_elem.get_attribute("textContent") or "")
                                
                                if size_text:
                                    size_text = size_text.strip()
                                    # Проверяем, что это размер (число от 20 до 200 или буквенные размеры)
                                    if re.match(r'^(\d{2,3}|XS|S|M|L|XL|XXL|XXXL|2XL|3XL|4XL|5XL|6XL|EU|US|UK|\d+\.\d+)$', size_text, re.IGNORECASE):
                                        raw_sizes.append(size_text)
                                    # Также пробуем извлечь размер из текста типа "Размер 42", "Size M"
                                    size_match = re.search(r'(?:размер|size)[:\s]*(\d{2,3}|XS|S|M|L|XL|XXL)', size_text, re.IGNORECASE)
                                    if size_match:
                                        raw_sizes.append(size_match.group(1))
                            except:
                                continue
                    except:
                        continue
                
                # Способ 3: Поиск в тексте страницы
                if not raw_sizes:
                    try:
                        page_text = self.driver.page_source
                        # Паттерны для поиска размеров
                        size_patterns = [
                            r'"sizes":\s*\[([^\]]+)\]',
                            r'"sizeList":\s*\[([^\]]+)\]',
                            r'"availableSizes":\s*\[([^\]]+)\]',
                            r'data-sizes=["\']([^"\']+)["\']',
                            r'data-size-list=["\']([^"\']+)["\']',
                        ]
                        
                        for pattern in size_patterns:
                            matches = re.findall(pattern, page_text, re.IGNORECASE)
                            if matches:
                                sizes_str = matches[0]
                                # Разбиваем по запятым и извлекаем размеры
                                sizes_parts = re.split(r'[,;|]', sizes_str)
                                for part in sizes_parts:
                                    size_match = re.search(r'(\d{2,3}|XS|S|M|L|XL|XXL)', part, re.IGNORECASE)
                                    if size_match:
                                        raw_sizes.append(size_match.group(1))
                                if raw_sizes:
                                    break
                    except:
                        pass
                
                # Способ 4: Поиск через JavaScript выполнение
                if not raw_sizes:
                    try:
                        sizes_js = self.driver.execute_script("""
                            var sizes = [];
                            
                            function findSizes(obj, depth) {
                                if (depth > 15 || typeof obj !== 'object' || obj === null) return [];
                                var foundSizes = [];
                                
                                // Проверяем приоритетные пути
                                if (obj.product && obj.product.sizes) {
                                    if (Array.isArray(obj.product.sizes)) {
                                        foundSizes = obj.product.sizes.map(function(s) { return String(s).trim(); });
                                    } else if (typeof obj.product.sizes === 'string') {
                                        foundSizes = obj.product.sizes.split(/[,;|]/).map(function(s) { return s.trim(); });
                                    }
                                }
                                if (obj.product && obj.product.sizeList && Array.isArray(obj.product.sizeList)) {
                                    foundSizes = foundSizes.concat(obj.product.sizeList.map(function(s) { return String(s).trim(); }));
                                }
                                if (obj.data && obj.data.product && obj.data.product.sizes) {
                                    if (Array.isArray(obj.data.product.sizes)) {
                                        foundSizes = foundSizes.concat(obj.data.product.sizes.map(function(s) { return String(s).trim(); }));
                                    }
                                }
                                
                                // Рекурсивный поиск
                                for (var key in obj) {
                                    if (obj.hasOwnProperty(key)) {
                                        var keyLower = key.toLowerCase();
                                        if ((keyLower.includes('size') || keyLower.includes('размер')) && 
                                            (Array.isArray(obj[key]) || typeof obj[key] === 'string')) {
                                            if (Array.isArray(obj[key])) {
                                                foundSizes = foundSizes.concat(obj[key].map(function(s) { return String(s).trim(); }));
                                            } else if (typeof obj[key] === 'string') {
                                                var parts = obj[key].split(/[,;|]/);
                                                foundSizes = foundSizes.concat(parts.map(function(s) { return s.trim(); }));
                                            }
                                        }
                                        if (typeof obj[key] === 'object') {
                                            var result = findSizes(obj[key], depth + 1);
                                            if (result.length > 0) {
                                                foundSizes = foundSizes.concat(result);
                                            }
                                        }
                                    }
                                }
                                return foundSizes;
                            }
                            
                            // Из window.__STATE__
                            if (window.__STATE__) {
                                sizes = findSizes(window.__STATE__, 0);
                            }
                            
                            // Из window.__WB_DATA__
                            if (sizes.length === 0 && window.__WB_DATA__) {
                                sizes = findSizes(window.__WB_DATA__, 0);
                            }
                            
                            // Из window.__INITIAL_STATE__
                            if (sizes.length === 0 && window.__INITIAL_STATE__) {
                                sizes = findSizes(window.__INITIAL_STATE__, 0);
                            }
                            
                            // Из window.__NEXT_DATA__
                            if (sizes.length === 0 && window.__NEXT_DATA__ && window.__NEXT_DATA__.props && window.__NEXT_DATA__.props.pageProps) {
                                sizes = findSizes(window.__NEXT_DATA__.props.pageProps, 0);
                            }
                            
                            // Пробуем найти в DOM через querySelector
                            if (sizes.length === 0) {
                                var sizeElems = document.querySelectorAll('[data-size], [data-value], [class*="size"], [class*="размер"]');
                                for (var i = 0; i < sizeElems.length; i++) {
                                    var elem = sizeElems[i];
                                    var sizeAttr = elem.getAttribute('data-size') || elem.getAttribute('data-value') || elem.getAttribute('value');
                                    if (sizeAttr) {
                                        var sizeText = String(sizeAttr).trim();
                                        if (/^(\\d{2,3}|XS|S|M|L|XL|XXL)$/i.test(sizeText)) {
                                            sizes.push(sizeText);
                                        }
                                    }
                                    var text = elem.textContent || elem.innerText || '';
                                    var match = text.match(/^(\\d{2,3}|XS|S|M|L|XL|XXL)$/i);
                                    if (match) {
                                        sizes.push(match[1]);
                                    }
                                }
                            }
                            
                            return sizes;
                        """)
                        if sizes_js and isinstance(sizes_js, list):
                            raw_sizes.extend([str(s).strip() for s in sizes_js if s])
                    except:
                        pass
                
                # Способ 5: Поиск в видимом тексте страницы
                if not raw_sizes:
                    try:
                        visible_text = self.driver.find_element(By.TAG_NAME, "body").text
                        # Ищем паттерны типа "Размер: 42, 44, 46" или "Sizes: S, M, L"
                        size_patterns = [
                            r'(?:размер|size)[:\s]+([\d\s,;|XSMLXL]+)',
                            r'размеры[:\s]+([\d\s,;|XSMLXL]+)',
                            r'sizes[:\s]+([\d\s,;|XSMLXL]+)',
                        ]
                        
                        for pattern in size_patterns:
                            matches = re.findall(pattern, visible_text, re.IGNORECASE)
                            if matches:
                                sizes_str = matches[0]
                                # Разбиваем по разделителям
                                sizes_parts = re.split(r'[,;|]', sizes_str)
                                for part in sizes_parts:
                                    size_match = re.search(r'(\d{2,3}|XS|S|M|L|XL|XXL|XXXL|2XL|3XL)', part.strip(), re.IGNORECASE)
                                    if size_match:
                                        raw_sizes.append(size_match.group(1))
                                if raw_sizes:
                                    break
                    except:
                        pass
                
                # Фильтруем и нормализуем размеры
                if raw_sizes:
                    # Удаляем дубликаты и сортируем
                    unique_sizes = []
                    seen = set()
                    for size in raw_sizes:
                        size_clean = str(size).strip().upper()
                        # Проверяем, что это валидный размер
                        if re.match(r'^(\d{2,3}|XS|S|M|L|XL|XXL|XXXL|2XL|3XL|4XL|5XL|6XL)$', size_clean, re.IGNORECASE):
                            if size_clean not in seen:
                                unique_sizes.append(size)
                                seen.add(size_clean)
                    
                    if unique_sizes:
                        # Сортируем размеры (сначала буквенные, потом числовые)
                        def sort_key(size):
                            size_str = str(size).upper()
                            if size_str.isdigit():
                                return (1, int(size_str))
                            else:
                                return (0, size_str)
                        
                        unique_sizes.sort(key=sort_key)
                        product_data["sizes"] = ", ".join(unique_sizes)
                        print(f"    Размеры найдены: {product_data['sizes']}")
                    else:
                        product_data["sizes"] = None
                        print(f"    Размеры не найдены для товара {product_id}")
                else:
                    product_data["sizes"] = None
                    print(f"    Размеры не найдены для товара {product_id}")
                
                #  Остатки - пробуем несколько способов
                product_data["quantity"] = None
                
                # Ждем загрузки динамического контента для остатков
                try:
                    time.sleep(1)
                    # Скроллим к области с остатками 
                    self.driver.execute_script("window.scrollTo(0, 500);")
                    time.sleep(1.5)
                    self.driver.execute_script("window.scrollTo(0, 0);")
                    time.sleep(1)
                except:
                    pass
                
                # Способ 1: Из window.__STATE__ и window.__WB_DATA__ (рекурсивный поиск)
                for attempt in range(2):
                    try:
                        state = self.driver.execute_script("""
                            return window.__STATE__ || window.__INITIAL_STATE__ || 
                                   window.__WB_DATA__ || window.wbData || window.data || 
                                   (window.__NEXT_DATA__ && window.__NEXT_DATA__.props && window.__NEXT_DATA__.props.pageProps) || {};
                        """)
                        if state:
                            def find_quantity_in_state(obj, depth=0, path=""):
                                if depth > 15:
                                    return None
                                
                                if isinstance(obj, dict):
                                    # Проверяем приоритетные пути
                                    priority_paths = [
                                        ("product", "quantity"),
                                        ("product", "stock"),
                                        ("product", "availableQuantity"),
                                        ("product", "inStock"),
                                        ("product", "count"),
                                        ("product", "amount"),
                                        ("data", "product", "quantity"),
                                        ("productData", "quantity"),
                                        ("card", "quantity"),
                                        ("quantity"),
                                        ("stock"),
                                        ("availableQuantity"),
                                        ("inStock"),
                                        ("count"),
                                        ("amount"),
                                    ]
                                    
                                    # Проверяем приоритетные пути
                                    for path_parts in priority_paths:
                                        current = obj
                                        found = True
                                        for part in path_parts:
                                            if isinstance(current, dict) and part in current:
                                                current = current[part]
                                            else:
                                                found = False
                                                break
                                        if found and current is not None:
                                            if isinstance(current, (int, float)) and current >= 0:
                                                return int(current)
                                            elif isinstance(current, str):
                                                # Пробуем извлечь число из строки
                                                quantity_match = re.search(r'(\d+)', current)
                                                if quantity_match:
                                                    val = int(quantity_match.group(1))
                                                    if val >= 0:
                                                        return val
                                    
                                    # Рекурсивный поиск по всем ключам
                                    for key, value in obj.items():
                                        key_lower = key.lower()
                                        if key_lower in ["quantity", "stock", "availablequantity", "instock", 
                                                         "count", "amount", "остаток", "остатки", "количество",
                                                         "available", "available_count", "stock_count", "qty"]:
                                            if isinstance(value, (int, float)) and value >= 0:
                                                return int(value)
                                            elif isinstance(value, str):
                                                quantity_match = re.search(r'(\d+)', value)
                                                if quantity_match:
                                                    val = int(quantity_match.group(1))
                                                    if val >= 0:
                                                        return val
                                            elif isinstance(value, dict):
                                                # Если значение - словарь, ищем внутри него
                                                nested = find_quantity_in_state(value, depth + 1, path + "." + key)
                                                if nested is not None:
                                                    return nested
                                        result = find_quantity_in_state(value, depth + 1, path + "." + key)
                                        if result is not None:
                                            return result
                                elif isinstance(obj, list):
                                    for idx, item in enumerate(obj):
                                        result = find_quantity_in_state(item, depth + 1, path + f"[{idx}]")
                                        if result is not None:
                                            return result
                                return None
                            
                            found_quantity = find_quantity_in_state(state)
                            if found_quantity is not None and found_quantity >= 0:
                                product_data["quantity"] = found_quantity
                                print(f"    Остатки найдены в __STATE__ (попытка {attempt+1}): {found_quantity}")
                                break
                        if product_data["quantity"] is not None:
                            break
                        if attempt == 0:
                            time.sleep(1.5)
                    except Exception as e:
                        if attempt == 0:
                            time.sleep(1.5)
                
                # Способ 2: Из DOM элементов (различные селекторы)
                if product_data["quantity"] is None:
                    quantity_selectors = [
                        # Специфичные селекторы для Wildberries
                        "[class*='quantity']",
                        "[class*='stock']",
                        "[class*='available']",
                        "[class*='count']",
                        "[class*='amount']",
                        "[class*='остаток']",
                        "[class*='остатки']",
                        "[data-quantity]",
                        "[data-stock]",
                        "[data-count]",
                        "[data-amount]",
                        "[data-value]",
                        "[itemprop='availability']",
                        "span[class*='quantity']",
                        "div[class*='quantity']",
                        "span[class*='stock']",
                        "div[class*='stock']",
                        "[aria-label*='остаток']",
                        "[aria-label*='количество']",
                        "[title*='остаток']",
                        "[title*='количество']",
                    ]
                    
                    for selector in quantity_selectors:
                        try:
                            quantity_elem = self.driver.find_element(By.CSS_SELECTOR, selector)
                            # Пробуем разные способы получения количества
                            quantity_text = (quantity_elem.get_attribute("data-quantity") or 
                                           quantity_elem.get_attribute("data-stock") or
                                           quantity_elem.get_attribute("data-count") or
                                           quantity_elem.get_attribute("data-amount") or
                                           quantity_elem.get_attribute("data-value") or
                                           quantity_elem.get_attribute("value") or
                                           quantity_elem.get_attribute("aria-label") or 
                                           quantity_elem.get_attribute("title") or
                                           quantity_elem.text or 
                                           quantity_elem.get_attribute("innerText") or
                                           quantity_elem.get_attribute("textContent") or "")
                            
                            if quantity_text:
                                # Ищем число в тексте
                                quantity_patterns = [
                                    r'(\d+)\s*шт',  # "123 шт"
                                    r'(\d+)\s*штук',  # "123 штук"
                                    r'(\d+)\s*ед',  # "123 ед"
                                    r'в\s+наличии[:\s]*(\d+)',  # "в наличии: 123"
                                    r'остаток[ов]*[:\s]*(\d+)',  # "остаток: 123"
                                    r'количество[:\s]*(\d+)',  # "количество: 123"
                                    r'(\d+)'  # Просто число
                                ]
                                
                                for pattern in quantity_patterns:
                                    quantity_match = re.search(pattern, str(quantity_text), re.IGNORECASE)
                                    if quantity_match:
                                        val = int(quantity_match.group(1))
                                        if val >= 0:
                                            product_data["quantity"] = val
                                            print(f"    Остатки найдены через селектор '{selector}': {val}")
                                            break
                                if product_data["quantity"] is not None:
                                    break
                        except:
                            continue
                
                # Способ 3: Поиск в тексте страницы (поиск паттернов)
                if product_data["quantity"] is None:
                    try:
                        page_text = self.driver.page_source
                        # Паттерны для поиска остатков
                        quantity_patterns = [
                            r'"quantity":\s*(\d+)',
                            r'"stock":\s*(\d+)',
                            r'"availableQuantity":\s*(\d+)',
                            r'"inStock":\s*(\d+)',
                            r'"count":\s*(\d+)',
                            r'"amount":\s*(\d+)',
                            r'data-quantity=["\'](\d+)["\']',
                            r'data-stock=["\'](\d+)["\']',
                            r'data-count=["\'](\d+)["\']',
                            r'quantity["\']?\s*[:=]\s*["\']?(\d+)',
                            r'stock["\']?\s*[:=]\s*["\']?(\d+)',
                        ]
                        
                        for pattern in quantity_patterns:
                            matches = re.findall(pattern, page_text, re.IGNORECASE)
                            if matches:
                                try:
                                    val = int(matches[0])
                                    if val >= 0:
                                        product_data["quantity"] = val
                                        print(f"    Остатки найдены в тексте страницы: {val}")
                                        break
                                except:
                                    pass
                    except:
                        pass
                
                # Способ 4: Поиск через JavaScript выполнение
                if product_data["quantity"] is None:
                    try:
                        quantity_js = self.driver.execute_script("""
                            var quantity = null;
                            
                            function findQuantity(obj, depth) {
                                if (depth > 15 || typeof obj !== 'object' || obj === null) return null;
                                
                                // Проверяем приоритетные пути
                                if (obj.product && (obj.product.quantity || obj.product.stock || obj.product.availableQuantity || obj.product.inStock)) {
                                    var val = obj.product.quantity || obj.product.stock || obj.product.availableQuantity || obj.product.inStock;
                                    if (typeof val === 'number' && val >= 0) return Math.floor(val);
                                    if (typeof val === 'string') {
                                        var match = val.match(/(\\d+)/);
                                        if (match) {
                                            var num = parseInt(match[1]);
                                            if (num >= 0) return num;
                                        }
                                    }
                                }
                                if (obj.data && obj.data.product && (obj.data.product.quantity || obj.data.product.stock)) {
                                    var val = obj.data.product.quantity || obj.data.product.stock;
                                    if (typeof val === 'number' && val >= 0) return Math.floor(val);
                                }
                                if (obj.productData && (obj.productData.quantity || obj.productData.stock)) {
                                    var val = obj.productData.quantity || obj.productData.stock;
                                    if (typeof val === 'number' && val >= 0) return Math.floor(val);
                                }
                                
                                // Рекурсивный поиск
                                for (var key in obj) {
                                    if (obj.hasOwnProperty(key)) {
                                        var keyLower = key.toLowerCase();
                                        if ((keyLower.includes('quantity') || keyLower.includes('stock') || keyLower.includes('count') || 
                                             keyLower.includes('amount') || keyLower.includes('available')) && 
                                            (typeof obj[key] === 'number' || typeof obj[key] === 'string')) {
                                            if (typeof obj[key] === 'number' && obj[key] >= 0) {
                                                return Math.floor(obj[key]);
                                            } else if (typeof obj[key] === 'string') {
                                                var match = obj[key].match(/(\\d+)/);
                                                if (match) {
                                                    var val = parseInt(match[1]);
                                                    if (val >= 0) return val;
                                                }
                                            }
                                        }
                                        if (typeof obj[key] === 'object') {
                                            var result = findQuantity(obj[key], depth + 1);
                                            if (result !== null) return result;
                                        }
                                    }
                                }
                                return null;
                            }
                            
                            // Из window.__STATE__
                            if (window.__STATE__) {
                                quantity = findQuantity(window.__STATE__, 0);
                            }
                            
                            // Из window.__WB_DATA__
                            if (quantity === null && window.__WB_DATA__) {
                                quantity = findQuantity(window.__WB_DATA__, 0);
                            }
                            
                            // Из window.__INITIAL_STATE__
                            if (quantity === null && window.__INITIAL_STATE__) {
                                quantity = findQuantity(window.__INITIAL_STATE__, 0);
                            }
                            
                            // Из window.__NEXT_DATA__
                            if (quantity === null && window.__NEXT_DATA__ && window.__NEXT_DATA__.props && window.__NEXT_DATA__.props.pageProps) {
                                quantity = findQuantity(window.__NEXT_DATA__.props.pageProps, 0);
                            }
                            
                            // Пробуем найти в DOM через querySelector
                            if (quantity === null) {
                                var quantityElems = document.querySelectorAll('[data-quantity], [data-stock], [data-count], [class*="quantity"], [class*="stock"], [class*="остаток"]');
                                for (var i = 0; i < quantityElems.length; i++) {
                                    var elem = quantityElems[i];
                                    var quantityAttr = elem.getAttribute('data-quantity') || elem.getAttribute('data-stock') || elem.getAttribute('data-count') || elem.getAttribute('value');
                                    if (quantityAttr) {
                                        var val = parseInt(quantityAttr);
                                        if (!isNaN(val) && val >= 0) {
                                            quantity = val;
                                            break;
                                        }
                                    }
                                    var text = elem.textContent || elem.innerText || '';
                                    var match = text.match(/(\\d+)\\s*(?:шт|штук|ед|в\\s+наличии)/i);
                                    if (match) {
                                        var val = parseInt(match[1]);
                                        if (!isNaN(val) && val >= 0) {
                                            quantity = val;
                                            break;
                                        }
                                    }
                                }
                            }
                            
                            return quantity;
                        """)
                        if quantity_js is not None and isinstance(quantity_js, (int, float)) and quantity_js >= 0:
                            product_data["quantity"] = int(quantity_js)
                            print(f"    Остатки найдены через JavaScript: {quantity_js}")
                    except:
                        pass
                
                # Способ 5: Поиск в видимом тексте страницы
                if product_data["quantity"] is None:
                    try:
                        visible_text = self.driver.find_element(By.TAG_NAME, "body").text
                        # Ищем паттерны типа "В наличии: 123", "Остаток: 123 шт"
                        quantity_patterns = [
                            r'в\s+наличии[:\s]*(\d+)',
                            r'остаток[ов]*[:\s]*(\d+)',
                            r'количество[:\s]*(\d+)',
                            r'(\d+)\s*шт',
                            r'(\d+)\s*штук',
                            r'(\d+)\s*ед',
                        ]
                        
                        found_quantities = []
                        for pattern in quantity_patterns:
                            matches = re.findall(pattern, visible_text, re.IGNORECASE)
                            for match in matches:
                                try:
                                    val = int(match)
                                    if val >= 0:
                                        found_quantities.append(val)
                                except:
                                    pass
                        
                        # Если нашли несколько значений, берем наибольшее 
                        if found_quantities:
                            val = max(found_quantities)
                            product_data["quantity"] = val
                            print(f"    Остатки найдены в видимом тексте страницы: {val}")
                    except:
                        pass
                
                # Способ 6: Проверка текстовых индикаторов наличия (если точное количество не найдено)
                if product_data["quantity"] is None:
                    try:
                        page_text_lower = self.driver.page_source.lower()
                        visible_text_lower = self.driver.find_element(By.TAG_NAME, "body").text.lower()
                        combined_text = page_text_lower + " " + visible_text_lower
                        
                        # Проверяем различные индикаторы наличия
                        if any(phrase in combined_text for phrase in ["нет в наличии", "недоступен", "распродан", "out of stock", "unavailable"]):
                            product_data["quantity"] = 0
                            print(f"    Остатки: 0 (товар не в наличии)")
                        elif any(phrase in combined_text for phrase in ["мало", "заканчивается", "few left", "low stock", "ending soon"]):
                            product_data["quantity"] = 1
                            print(f"    Остатки: 1 (мало товара)")
                        elif any(phrase in combined_text for phrase in ["в наличии", "доступен", "available", "in stock"]):
                            # Если есть индикатор наличия, но нет точного количества, ставим None
                            # (или можно поставить какое-то значение по умолчанию, например 999)
                            product_data["quantity"] = None
                            print(f"    Остатки: товар в наличии, но точное количество не указано")
                    except:
                        pass
                
                # Убеждаемся, что остатки установлены (None если не найдены)
                if product_data.get("quantity") is None:
                    product_data["quantity"] = None
                
                # Отладочный вывод остатков
                if product_data["quantity"] is not None:
                    print(f"    Остатки найдены: {product_data['quantity']} (тип: {type(product_data['quantity'])})")
                else:
                    print(f"    Остатки не найдены для товара {product_id}")
                
                #  Рейтинг - пробуем несколько способов
                product_data["rating"] = None
                
                # Ждем загрузки динамического контента и скроллим для загрузки рейтинга
                try:
                    # Скроллим к области с рейтингом 
                    self.driver.execute_script("window.scrollTo(0, 300);")
                    time.sleep(2)
                    # Скроллим обратно наверх
                    self.driver.execute_script("window.scrollTo(0, 0);")
                    time.sleep(2)
                    # Дополнительное ожидание для загрузки динамического контента
                    time.sleep(1.5)
                    # Пробуем кликнуть на область с рейтингом для активации загрузки
                    try:
                        rating_area = self.driver.find_elements(By.CSS_SELECTOR, "[class*='rating'], [class*='star'], [class*='review']")
                        if rating_area:
                            self.driver.execute_script("arguments[0].scrollIntoView({behavior: 'smooth', block: 'center'});", rating_area[0])
                            time.sleep(1)
                    except:
                        pass
                except:
                    pass
                
                # Способ 1: Из window.__STATE__ и window.__WB_DATA__ (рекурсивный поиск) - пробуем несколько раз
                for attempt in range(3):
                    try:
                        state = self.driver.execute_script("""
                            return window.__STATE__ || window.__INITIAL_STATE__ || 
                                   window.__WB_DATA__ || window.wbData || window.data || 
                                   (window.__NEXT_DATA__ && window.__NEXT_DATA__.props && window.__NEXT_DATA__.props.pageProps) || {};
                        """)
                        if state:
                            def find_rating_in_state(obj, depth=0, path=""):
                                if depth > 15:  # Увеличиваем глубину поиска
                                    return None
                                if isinstance(obj, dict):
                                    # Сначала проверяем прямые пути к рейтингу 
                                    priority_paths = [
                                        ("product", "rating"),
                                        ("product", "reviewRating", "ratingValue"),
                                        ("data", "product", "rating"),
                                        ("productData", "rating"),
                                        ("card", "rating"),
                                        ("rating"),
                                        ("reviewRating", "ratingValue"),
                                        ("aggregateRating", "ratingValue"),
                                        ("averageRating"),
                                    ]
                                    
                                    # Проверяем приоритетные пути
                                    for path_parts in priority_paths:
                                        current = obj
                                        found = True
                                        for part in path_parts:
                                            if isinstance(current, dict) and part in current:
                                                current = current[part]
                                            else:
                                                found = False
                                                break
                                        if found and current is not None:
                                            if isinstance(current, (int, float)):
                                                val = float(current)
                                                if 0 <= val <= 10:
                                                    return val
                                            elif isinstance(current, str):
                                                rating_match = re.search(r'(\d+[.,]\d+|\d+)', current.replace(',', '.'))
                                                if rating_match:
                                                    val = float(rating_match.group(1).replace(',', '.'))
                                                    if 0 <= val <= 10:
                                                        return val
                                    
                                    # Рекурсивный поиск по всем ключам
                                    for key, value in obj.items():
                                        key_lower = key.lower()
                                        if key_lower in ["rating", "reviewrating", "ratingvalue", "averagerating", 
                                                         "productrating", "stars", "score", "rate", "star", 
                                                         "avg_rating", "average_rating", "product_rating",
                                                         "review_rating", "aggregaterating", "aggregate_rating",
                                                         "userrating", "user_rating", "wb_rating"]:
                                            if isinstance(value, (int, float)):
                                                val = float(value)
                                                if 0 <= val <= 10:
                                                    return val
                                            elif isinstance(value, str):
                                                # Пробуем извлечь число из строки
                                                rating_match = re.search(r'(\d+[.,]\d+|\d+)', value.replace(',', '.'))
                                                if rating_match:
                                                    val = float(rating_match.group(1).replace(',', '.'))
                                                    if 0 <= val <= 10:
                                                        return val
                                            elif isinstance(value, dict):
                                                # Если значение - словарь, ищем внутри него
                                                nested = find_rating_in_state(value, depth + 1, path + "." + key)
                                                if nested is not None:
                                                    return nested
                                        result = find_rating_in_state(value, depth + 1, path + "." + key)
                                        if result is not None:
                                            return result
                                elif isinstance(obj, list):
                                    for idx, item in enumerate(obj):
                                        result = find_rating_in_state(item, depth + 1, path + f"[{idx}]")
                                        if result is not None:
                                            return result
                                return None
                            
                            found_rating = find_rating_in_state(state)
                            if found_rating is not None:
                                # Нормализуем рейтинг (если больше 5, возможно в 10-балльной шкале)
                                if found_rating > 5 and found_rating <= 10:
                                    found_rating = found_rating / 2  # Преобразуем 10-балльную в 5-балльную
                                elif found_rating > 10:
                                    found_rating = found_rating / 10  # Преобразуем 100-балльную в 5-балльную
                                if 0 <= found_rating <= 5:
                                    product_data["rating"] = found_rating
                                    print(f"    Рейтинг найден в __STATE__ (попытка {attempt+1}): {found_rating}")
                                    break
                        if product_data["rating"] is not None:
                            break
                        # Если не нашли, ждем немного и пробуем еще раз
                        if attempt < 2:
                            time.sleep(2)
                    except Exception as e:
                        if attempt < 2:
                            time.sleep(2)
                
                # Способ 2: Из DOM элементов (различные селекторы, специфичные для Wildberries)
                if product_data["rating"] is None:
                    rating_selectors = [
                        # Специфичные селекторы для Wildberries (приоритетные)
                        "[class*='product-rating__value']",
                        "[class*='rating__value']",
                        "[class*='product-card-rating__value']",
                        "[class*='wb-rating__value']",
                        "[class*='stars-rating__value']",
                        "[class*='review-rating__value']",
                        # Общие селекторы
                        ".product-rating",
                        ".rating-value",
                        "[class*='product-rating']",
                        "[class*='rating-value']",
                        "[class*='stars-rating']",
                        "[class*='review-rating']",
                        "[class*='rating']",
                        "[class*='star']",
                        "[data-rating]",
                        "[data-rating-value]",
                        "[itemprop='ratingValue']",
                        "meta[property='product:rating:value']",
                        "[class*='wb-rating']",
                        "[class*='product-card-rating']",
                        "span[class*='rating']",
                        "div[class*='rating']",
                        "[class*='stars']",
                        "[class*='star-rating']",
                        "[aria-label*='рейтинг']",
                        "[aria-label*='rating']",
                        "[title*='рейтинг']",
                        "[title*='rating']",
                        # Поиск в тексте элементов с рейтингом
                        "*[class*='rating']",
                        "*[class*='star']",
                        # Дополнительные селекторы для Wildberries
                        "[class*='product__rating']",
                        "[class*='card__rating']",
                        "[class*='goods__rating']",
                        "[class*='item__rating']",
                        "[class*='productCard__rating']"
                    ]
                    
                    for selector in rating_selectors:
                        try:
                            if selector.startswith("meta"):
                                rating_elem = self.driver.find_element(By.CSS_SELECTOR, selector)
                                rating_text = rating_elem.get_attribute("content") or rating_elem.get_attribute("value")
                            else:
                                rating_elem = self.driver.find_element(By.CSS_SELECTOR, selector)
                                # Пробуем разные способы получения рейтинга (расширенный список)
                                rating_text = (rating_elem.get_attribute("data-rating") or 
                                             rating_elem.get_attribute("data-rating-value") or
                                             rating_elem.get_attribute("data-value") or
                                             rating_elem.get_attribute("value") or
                                             rating_elem.get_attribute("aria-label") or 
                                             rating_elem.get_attribute("title") or
                                             rating_elem.get_attribute("content") or
                                             rating_elem.text or 
                                             rating_elem.get_attribute("innerText") or
                                             rating_elem.get_attribute("textContent") or "")
                            
                            if rating_text:
                                # Ищем число с запятой или точкой (улучшенные паттерны)
                                rating_patterns = [
                                    r'(\d+[.,]\d+)\s*из\s*5',  # "4.5 из 5"
                                    r'(\d+[.,]\d+)\s*★',  # "4.5 ★"
                                    r'★\s*(\d+[.,]\d+)',  # "★ 4.5"
                                    r'(\d+[.,]\d+)',  # Просто число
                                    r'(\d+)'  # Целое число
                                ]
                                
                                for pattern in rating_patterns:
                                    rating_match = re.search(pattern, str(rating_text).replace(',', '.'), re.IGNORECASE)
                                    if rating_match:
                                        val = float(rating_match.group(1).replace(',', '.'))
                                        # Нормализуем рейтинг
                                        if val > 5 and val <= 10:
                                            val = val / 2
                                        elif val > 10:
                                            val = val / 10
                                        # Проверяем, что рейтинг в разумных пределах (0-5)
                                        if 0 <= val <= 5:
                                            product_data["rating"] = val
                                            print(f"    Рейтинг найден через селектор '{selector}': {val}")
                                            break
                                if product_data["rating"] is not None:
                                    break
                        except:
                            continue
                    if product_data["rating"] is not None:
                        pass  # Рейтинг найден, переходим дальше
                    
                    # Дополнительный поиск: ищем все элементы с текстом, содержащим рейтинг
                    if product_data["rating"] is None:
                        try:
                            # Ищем элементы, содержащие текст типа "4.5", "4,5", "4 из 5"
                            # Пробуем разные XPath селекторы для более широкого поиска
                            xpath_selectors = [
                                "//*[contains(text(), 'из 5')]",
                                "//*[contains(text(), '★')]",
                                "//*[contains(@class, 'rating')]",
                                "//*[contains(@class, 'star')]",
                                "//*[contains(@class, 'rate')]",
                                "//span[contains(@class, 'rating')]",
                                "//div[contains(@class, 'rating')]",
                                "//*[@data-rating]",
                                "//*[contains(@aria-label, 'рейтинг')]",
                                "//*[contains(@aria-label, 'rating')]"
                            ]
                            
                            for xpath in xpath_selectors:
                                try:
                                    all_elements = self.driver.find_elements(By.XPATH, xpath)
                                    for elem in all_elements[:30]:  # Ограничиваем количество элементов
                                        try:
                                            elem_text = elem.text.strip()
                                            # Ищем паттерны типа "4.5 из 5", "4,5", "★ 4.5"
                                            rating_patterns = [
                                                r'(\d+[.,]\d+)\s*из\s*5',
                                                r'(\d+[.,]\d+)\s*★',
                                                r'★\s*(\d+[.,]\d+)',
                                                r'(\d+[.,]\d+)\s*зв[её]зд',
                                                r'рейтинг[:\s]*(\d+[.,]\d+)',
                                                r'rating[:\s]*(\d+[.,]\d+)',
                                                r'^(\d+[.,]\d+)$',  # Просто число
                                                r'(\d+[.,]\d+)'  # Любое число с запятой/точкой
                                            ]
                                            for pattern in rating_patterns:
                                                match = re.search(pattern, elem_text, re.IGNORECASE)
                                                if match:
                                                    val = float(match.group(1).replace(',', '.'))
                                                    # Нормализуем рейтинг
                                                    if val > 5 and val <= 10:
                                                        val = val / 2
                                                    elif val > 10:
                                                        val = val / 10
                                                    if 0 <= val <= 5:
                                                        product_data["rating"] = val
                                                        print(f"    Рейтинг найден в тексте элемента (XPath: {xpath[:50]}): {val}")
                                                        break
                                            if product_data["rating"] is not None:
                                                break
                                        except:
                                            continue
                                    if product_data["rating"] is not None:
                                        break
                                except:
                                    continue
                            if product_data["rating"] is not None:
                                break
                        except:
                            continue
            
                # Способ 3: Из текста страницы (поиск паттернов типа "4.5", "4,5", "4 из 5")
                if product_data["rating"] is None:
                    try:
                        # Ищем рейтинг в различных форматах
                        page_text = self.driver.page_source
                        # Паттерны: "4.5", "4,5", "4 из 5", "rating: 4.5", "★ 4.5"
                        rating_patterns = [
                            r'rating[:\s]*(\d+[.,]\d+)',
                            r'рейтинг[:\s]*(\d+[.,]\d+)',
                            r'(\d+[.,]\d+)\s*из\s*5',
                            r'(\d+[.,]\d+)\s*★',
                            r'★[★\s]*(\d+[.,]\d+)',
                            r'(\d+[.,]\d+)\s*зв[её]зд',
                            r'data-rating=["\'](\d+[.,]\d+)["\']',
                            r'rating["\']?\s*[:=]\s*["\']?(\d+[.,]\d+)',
                            r'"rating":\s*(\d+[.,]\d+)',
                            r'"ratingValue":\s*(\d+[.,]\d+)',
                            r'ratingValue["\']?\s*[:=]\s*["\']?(\d+[.,]\d+)'
                        ]
                        
                        for pattern in rating_patterns:
                            matches = re.findall(pattern, page_text, re.IGNORECASE)
                            if matches:
                                try:
                                    val = float(matches[0].replace(',', '.'))
                                    # Нормализуем рейтинг
                                    if val > 5 and val <= 10:
                                        val = val / 2
                                    elif val > 10:
                                        val = val / 10
                                    if 0 <= val <= 5:
                                        product_data["rating"] = val
                                        print(f"    Рейтинг найден в тексте страницы: {val}")
                                        break
                                except:
                                    pass
                    except:
                        pass
            
                #  Поиск через JavaScript выполнение (прямой доступ к данным) - расширенный поиск
                if product_data["rating"] is None:
                    try:
                        rating_js = self.driver.execute_script("""
                            // Пробуем найти рейтинг в различных местах
                            var rating = null;
                            
                            function findRating(obj, depth) {
                                if (depth > 15 || typeof obj !== 'object' || obj === null) return null;
                                
                                // Проверяем приоритетные пути
                                if (obj.product && obj.product.rating) {
                                    var val = parseFloat(obj.product.rating);
                                    if (!isNaN(val) && val >= 0 && val <= 10) return val;
                                }
                                if (obj.product && obj.product.reviewRating && obj.product.reviewRating.ratingValue) {
                                    var val = parseFloat(obj.product.reviewRating.ratingValue);
                                    if (!isNaN(val) && val >= 0 && val <= 10) return val;
                                }
                                if (obj.data && obj.data.product && obj.data.product.rating) {
                                    var val = parseFloat(obj.data.product.rating);
                                    if (!isNaN(val) && val >= 0 && val <= 10) return val;
                                }
                                if (obj.productData && obj.productData.rating) {
                                    var val = parseFloat(obj.productData.rating);
                                    if (!isNaN(val) && val >= 0 && val <= 10) return val;
                                }
                                
                                // Рекурсивный поиск
                                for (var key in obj) {
                                    var keyLower = key.toLowerCase();
                                    if ((keyLower.includes('rating') || keyLower.includes('rate') || keyLower.includes('star')) && 
                                        (typeof obj[key] === 'number' || typeof obj[key] === 'string')) {
                                        var val = parseFloat(obj[key]);
                                        if (!isNaN(val) && val >= 0 && val <= 10) return val;
                                    }
                                    if (typeof obj[key] === 'object') {
                                        var result = findRating(obj[key], depth + 1);
                                        if (result !== null) return result;
                                    }
                                }
                                return null;
                            }
                            
                            // Из window.__STATE__
                            if (window.__STATE__) {
                                rating = findRating(window.__STATE__, 0);
                            }
                            
                            // Из window.__WB_DATA__
                            if (rating === null && window.__WB_DATA__) {
                                rating = findRating(window.__WB_DATA__, 0);
                            }
                            
                            // Из window.__INITIAL_STATE__
                            if (rating === null && window.__INITIAL_STATE__) {
                                rating = findRating(window.__INITIAL_STATE__, 0);
                            }
                            
                            // Из window.__NEXT_DATA__
                            if (rating === null && window.__NEXT_DATA__ && window.__NEXT_DATA__.props && window.__NEXT_DATA__.props.pageProps) {
                                rating = findRating(window.__NEXT_DATA__.props.pageProps, 0);
                            }
                            
                            // Из window.data
                            if (rating === null && window.data) {
                                rating = findRating(window.data, 0);
                            }
                            
                            // Пробуем найти в DOM через querySelector (расширенный поиск)
                            if (rating === null) {
                                var ratingElems = document.querySelectorAll('[data-rating], [data-rating-value], [data-value], [class*="rating"], [class*="star"], [class*="product-rating"], [class*="wb-rating"]');
                                for (var i = 0; i < ratingElems.length; i++) {
                                    var elem = ratingElems[i];
                                    // Проверяем атрибуты
                                    var ratingAttr = elem.getAttribute('data-rating') || 
                                                   elem.getAttribute('data-rating-value') || 
                                                   elem.getAttribute('data-value') ||
                                                   elem.getAttribute('value');
                                    if (ratingAttr) {
                                        var val = parseFloat(ratingAttr);
                                        if (!isNaN(val) && val >= 0 && val <= 10) {
                                            rating = val;
                                            break;
                                        }
                                    }
                                    // Проверяем текст элемента
                                    var text = elem.textContent || elem.innerText || '';
                                    var patterns = [
                                        /(\\d+[.,]\\d+)\\s*из\\s*5/i,
                                        /(\\d+[.,]\\d+)\\s*★/i,
                                        /★\\s*(\\d+[.,]\\d+)/i,
                                        /(\\d+[.,]\\d+)/,
                                        /(\\d+)/
                                    ];
                                    for (var p = 0; p < patterns.length; p++) {
                                        var match = text.match(patterns[p]);
                                        if (match) {
                                            var val = parseFloat(match[1].replace(',', '.'));
                                            if (!isNaN(val) && val >= 0 && val <= 10) {
                                                rating = val;
                                                break;
                                            }
                                        }
                                    }
                                    if (rating !== null) break;
                                }
                            }
                            
                            // Поиск в JSON-LD структурированных данных
                            if (rating === null) {
                                var jsonLdScripts = document.querySelectorAll('script[type="application/ld+json"]');
                                for (var i = 0; i < jsonLdScripts.length; i++) {
                                    try {
                                        var jsonData = JSON.parse(jsonLdScripts[i].textContent);
                                        rating = findRating(jsonData, 0);
                                        if (rating !== null) break;
                                    } catch(e) {}
                                }
                            }
                            
                            return rating;
                        """)
                        if rating_js is not None and not (isinstance(rating_js, float) and (rating_js != rating_js)):  # Проверка на NaN
                            val = float(rating_js)
                            if val > 5 and val <= 10:
                                val = val / 2
                            elif val > 10:
                                val = val / 10
                            if 0 <= val <= 5:
                                product_data["rating"] = val
                                print(f"    Рейтинг найден через JavaScript: {val}")
                    except:
                        pass
                
                # Способ 4: Из характеристик (если рейтинг указан там)
                if product_data["rating"] is None and characteristics:
                    try:
                        for char in characteristics:
                            char_name = char.get("name", "").lower()
                            if "рейтинг" in char_name or "rating" in char_name:
                                char_value = char.get("value", "")
                                rating_match = re.search(r'(\d+[.,]\d+|\d+)', str(char_value).replace(',', '.'))
                                if rating_match:
                                    val = float(rating_match.group(1).replace(',', '.'))
                                    if val > 5 and val <= 10:
                                        val = val / 2
                                    elif val > 10:
                                        val = val / 10
                                    if 0 <= val <= 5:
                                        product_data["rating"] = val
                                        break
                    except:
                        pass
                
                # Способ 5: Поиск через анализ всех элементов со звездами (подсчет активных звезд)
                if product_data["rating"] is None:
                    try:
                        # Ищем элементы со звездами и считаем активные
                        star_elements = self.driver.find_elements(By.CSS_SELECTOR, 
                            "[class*='star'], [class*='Star'], [class*='rating'], svg[class*='star'], i[class*='star'], span[class*='star']")
                        for star_elem in star_elements[:20]:  # Ограничиваем количество
                            try:
                                # Проверяем классы на наличие активных/заполненных звезд
                                classes = star_elem.get_attribute("class") or ""
                                # Ищем паттерны типа "star-active", "star-filled", "star-5" и т.д.
                                if any(x in classes.lower() for x in ['active', 'filled', 'full', 'selected']):
                                    # Пробуем найти родительский элемент с рейтингом
                                    parent = star_elem.find_element(By.XPATH, "./ancestor::*[contains(@class, 'rating') or contains(@class, 'star')][1]")
                                    if parent:
                                        parent_text = parent.text or parent.get_attribute("aria-label") or parent.get_attribute("title") or ""
                                        rating_match = re.search(r'(\d+[.,]\d+|\d+)', parent_text.replace(',', '.'))
                                        if rating_match:
                                            val = float(rating_match.group(1).replace(',', '.'))
                                            if val > 5 and val <= 10:
                                                val = val / 2
                                            elif val > 10:
                                                val = val / 10
                                            if 0 <= val <= 5:
                                                product_data["rating"] = val
                                                print(f"    Рейтинг найден через звезды: {val}")
                                                break
                            except:
                                continue
                    except:
                        pass
                
                # Способ 6: Поиск через все скрипты на странице (включая встроенные данные)
                if product_data["rating"] is None:
                    try:
                        scripts = self.driver.find_elements(By.TAG_NAME, "script")
                        for script in scripts:
                            try:
                                script_content = script.get_attribute("innerHTML") or script.get_attribute("textContent") or ""
                                # Ищем паттерны типа "rating": 4.5, rating: 4.5, "ratingValue": 4.5
                                rating_patterns = [
                                    r'["\']rating["\']\s*:\s*(\d+[.,]\d+)',
                                    r'rating["\']?\s*[:=]\s*["\']?(\d+[.,]\d+)',
                                    r'["\']ratingValue["\']\s*:\s*(\d+[.,]\d+)',
                                    r'ratingValue["\']?\s*[:=]\s*["\']?(\d+[.,]\d+)',
                                    r'["\']averageRating["\']\s*:\s*(\d+[.,]\d+)',
                                    r'averageRating["\']?\s*[:=]\s*["\']?(\d+[.,]\d+)',
                                    r'["\']productRating["\']\s*:\s*(\d+[.,]\d+)',
                                ]
                                for pattern in rating_patterns:
                                    matches = re.findall(pattern, script_content, re.IGNORECASE)
                                    if matches:
                                        val = float(matches[0].replace(',', '.'))
                                        if val > 5 and val <= 10:
                                            val = val / 2
                                        elif val > 10:
                                            val = val / 10
                                        if 0 <= val <= 5:
                                            product_data["rating"] = val
                                            print(f"    Рейтинг найден в скрипте: {val}")
                                            break
                                if product_data["rating"] is not None:
                                    break
                            except:
                                continue
                    except:
                        pass
                
                # Способ 7: Поиск через все мета-теги и скрытые элементы
                if product_data["rating"] is None:
                    try:
                        # Ищем во всех мета-тегах
                        meta_tags = self.driver.find_elements(By.TAG_NAME, "meta")
                        for meta in meta_tags:
                            try:
                                property_attr = meta.get_attribute("property") or meta.get_attribute("name") or ""
                                content = meta.get_attribute("content") or ""
                                if "rating" in property_attr.lower() or "rating" in content.lower():
                                    rating_match = re.search(r'(\d+[.,]\d+|\d+)', content.replace(',', '.'))
                                    if rating_match:
                                        val = float(rating_match.group(1).replace(',', '.'))
                                        if val > 5 and val <= 10:
                                            val = val / 2
                                        elif val > 10:
                                            val = val / 10
                                        if 0 <= val <= 5:
                                            product_data["rating"] = val
                                            print(f"    Рейтинг найден в мета-теге: {val}")
                                            break
                            except:
                                continue
                        if product_data["rating"] is None:
                            # Ищем в скрытых элементах
                            hidden_elements = self.driver.find_elements(By.CSS_SELECTOR, 
                                "[style*='display: none'], [style*='display:none'], [hidden], [aria-hidden='true']")
                            for elem in hidden_elements[:30]:  # Ограничиваем количество
                                try:
                                    elem_text = elem.text or elem.get_attribute("data-rating") or elem.get_attribute("data-value") or ""
                                    if elem_text:
                                        rating_match = re.search(r'(\d+[.,]\d+|\d+)', str(elem_text).replace(',', '.'))
                                        if rating_match:
                                            val = float(rating_match.group(1).replace(',', '.'))
                                            if val > 5 and val <= 10:
                                                val = val / 2
                                            elif val > 10:
                                                val = val / 10
                                            if 0 <= val <= 5:
                                                product_data["rating"] = val
                                                print(f"    Рейтинг найден в скрытом элементе: {val}")
                                                break
                                except:
                                    continue
                    except:
                        pass
                
                # Способ 8: Поиск через API запросы (если есть доступ к network logs)
                if product_data["rating"] is None:
                    try:
                        # Пробуем найти рейтинг через выполнение JavaScript, который может делать API запросы
                        api_rating = self.driver.execute_script("""
                            // Пробуем найти рейтинг через возможные API endpoints
                            var rating = null;
                            
                            // Проверяем localStorage и sessionStorage
                            try {
                                var storageKeys = Object.keys(localStorage).concat(Object.keys(sessionStorage));
                                for (var i = 0; i < storageKeys.length; i++) {
                                    var key = storageKeys[i].toLowerCase();
                                    if (key.includes('rating') || key.includes('product')) {
                                        try {
                                            var value = localStorage.getItem(storageKeys[i]) || sessionStorage.getItem(storageKeys[i]);
                                            if (value) {
                                                var parsed = JSON.parse(value);
                                                var found = JSON.stringify(parsed).match(/"rating"\\s*:\\s*(\\d+[.,]\\d+|\\d+)/i);
                                                if (found) {
                                                    var val = parseFloat(found[1].replace(',', '.'));
                                                    if (!isNaN(val) && val >= 0 && val <= 10) {
                                                        rating = val;
                                                        break;
                                                    }
                                                }
                                            }
                                        } catch(e) {}
                                    }
                                }
                            } catch(e) {}
                            
                            // Пробуем найти в window объектах
                            for (var key in window) {
                                try {
                                    if (key.toLowerCase().includes('product') || key.toLowerCase().includes('card')) {
                                        var obj = window[key];
                                        if (obj && typeof obj === 'object') {
                                            var jsonStr = JSON.stringify(obj);
                                            var match = jsonStr.match(/"rating"\\s*:\\s*(\\d+[.,]\\d+|\\d+)/i);
                                            if (match) {
                                                var val = parseFloat(match[1].replace(',', '.'));
                                                if (!isNaN(val) && val >= 0 && val <= 10) {
                                                    rating = val;
                                                    break;
                                                }
                                            }
                                        }
                                    }
                                } catch(e) {}
                            }
                            
                            return rating;
                        """)
                        if api_rating is not None:
                            val = float(api_rating)
                            if val > 5 and val <= 10:
                                val = val / 2
                            elif val > 10:
                                val = val / 10
                            if 0 <= val <= 5:
                                product_data["rating"] = val
                                print(f"    Рейтинг найден через storage/API: {val}")
                    except:
                        pass
                
                # Способ 9: Финальный поиск по всему видимому тексту страницы
                if product_data["rating"] is None:
                    try:
                        # Получаем весь видимый текст страницы
                        visible_text = self.driver.find_element(By.TAG_NAME, "body").text
                        # Улучшенные паттерны для поиска рейтинга
                        rating_patterns = [
                            r'рейтинг[:\s]*(\d+[.,]\d+)',  # "рейтинг: 4.5"
                            r'rating[:\s]*(\d+[.,]\d+)',  # "rating: 4.5"
                            r'(\d+[.,]\d+)\s*из\s*5',  # "4.5 из 5"
                            r'(\d+[.,]\d+)\s*★',  # "4.5 ★"
                            r'★\s*(\d+[.,]\d+)',  # "★ 4.5"
                            r'(\d+[.,]\d+)\s*зв[её]зд',  # "4.5 звезд"
                            r'оценка[:\s]*(\d+[.,]\d+)',  # "оценка: 4.5"
                            r'(\d+[.,]\d+)\s*балл',  # "4.5 балл"
                            r'(\d+[.,]\d+)\s*\(',  # "4.5 (" - часто рейтинг идет перед скобкой
                        ]
                        
                        # Ищем все совпадения и выбираем наиболее вероятное значение
                        found_ratings = []
                        for pattern in rating_patterns:
                            matches = re.findall(pattern, visible_text, re.IGNORECASE)
                            for match in matches:
                                try:
                                    val = float(match.replace(',', '.'))
                                    if 0 <= val <= 10:
                                        found_ratings.append(val)
                                except:
                                    pass
                        
                        # Если нашли несколько значений, берем наиболее вероятное
                        if found_ratings:
                            # Фильтруем значения (убираем явно неправильные)
                            valid_ratings = [r for r in found_ratings if 0.5 <= r <= 5.5]
                            if valid_ratings:
                                # Берем первое значение в диапазоне 0-5 (наиболее вероятное)
                                # Или среднее, если все значения близки
                                valid_ratings_0_5 = [r for r in valid_ratings if 0 <= r <= 5]
                                if valid_ratings_0_5:
                                    # Берем первое найденное значение в правильном диапазоне
                                    val = valid_ratings_0_5[0]
                                else:
                                    # Если все значения больше 5, нормализуем
                                    val = valid_ratings[0]
                                    if val > 5 and val <= 10:
                                        val = val / 2
                                    elif val > 10:
                                        val = val / 10
                                
                                if 0 <= val <= 5:
                                    product_data["rating"] = val
                                    print(f"    Рейтинг найден в видимом тексте страницы: {val}")
                    except Exception as e:
                        pass
                
                # Способ 10: Финальная попытка с дополнительным ожиданием и повторным поиском
                if product_data["rating"] is None:
                    try:
                        print(f"    Попытка финального поиска рейтинга с дополнительным ожиданием...")
                        # Дополнительное ожидание и скроллинг
                        time.sleep(2)
                        # Скроллим по странице для загрузки динамического контента
                        for scroll_pos in [200, 400, 600, 0]:
                            self.driver.execute_script(f"window.scrollTo(0, {scroll_pos});")
                            time.sleep(0.5)
                        
                        # Повторяем поиск через JavaScript 
                        rating_js_final = self.driver.execute_script("""
                            var rating = null;
                            
                            // Расширенный поиск в window.__STATE__ с более глубоким анализом
                            function deepFindRating(obj, depth, path) {
                                if (depth > 20 || typeof obj !== 'object' || obj === null) return null;
                                
                                // Приоритетные пути для Wildberries
                                var priorityPaths = [
                                    ['product', 'rating'],
                                    ['product', 'reviewRating', 'ratingValue'],
                                    ['data', 'product', 'rating'],
                                    ['productData', 'rating'],
                                    ['card', 'rating'],
                                    ['rating'],
                                    ['aggregateRating', 'ratingValue'],
                                    ['averageRating'],
                                    ['value', 'rating'],
                                    ['product', 'value', 'rating']
                                ];
                                
                                for (var p = 0; p < priorityPaths.length; p++) {
                                    var current = obj;
                                    var found = true;
                                    for (var i = 0; i < priorityPaths[p].length; i++) {
                                        if (current && typeof current === 'object' && priorityPaths[p][i] in current) {
                                            current = current[priorityPaths[p][i]];
                                        } else {
                                            found = false;
                                            break;
                                        }
                                    }
                                    if (found && current !== null && current !== undefined) {
                                        var val = parseFloat(current);
                                        if (!isNaN(val) && val >= 0 && val <= 10) {
                                            return val;
                                        }
                                    }
                                }
                                
                                // Рекурсивный поиск
                                for (var key in obj) {
                                    if (obj.hasOwnProperty(key)) {
                                        var keyLower = key.toLowerCase();
                                        if ((keyLower.includes('rating') || keyLower.includes('rate') || keyLower.includes('star')) && 
                                            (typeof obj[key] === 'number' || typeof obj[key] === 'string')) {
                                            var val = parseFloat(obj[key]);
                                            if (!isNaN(val) && val >= 0 && val <= 10) {
                                                return val;
                                            }
                                        }
                                        if (typeof obj[key] === 'object') {
                                            var result = deepFindRating(obj[key], depth + 1, path + '.' + key);
                                            if (result !== null) return result;
                                        }
                                    }
                                }
                                return null;
                            }
                            
                            // Пробуем все возможные источники
                            var sources = [
                                window.__STATE__,
                                window.__INITIAL_STATE__,
                                window.__WB_DATA__,
                                window.__NEXT_DATA__ && window.__NEXT_DATA__.props && window.__NEXT_DATA__.props.pageProps,
                                window.data,
                                window.wbData
                            ];
                            
                            for (var s = 0; s < sources.length; s++) {
                                if (sources[s]) {
                                    rating = deepFindRating(sources[s], 0, '');
                                    if (rating !== null) break;
                                }
                            }
                            
                            return rating;
                        """)
                        
                        if rating_js_final is not None:
                            val = float(rating_js_final)
                            if val > 5 and val <= 10:
                                val = val / 2
                            elif val > 10:
                                val = val / 10
                            if 0 <= val <= 5:
                                product_data["rating"] = val
                                print(f"    Рейтинг найден в финальной попытке: {val}")
                    except Exception as e:
                        pass
                
                # Убеждаемся, что рейтинг установлен (None если не найден)
                if product_data.get("rating") is None:
                    product_data["rating"] = None
                
                # Отладочный вывод рейтинга
                if product_data["rating"] is not None:
                    print(f"     Рейтинг найден: {product_data['rating']} (тип: {type(product_data['rating'])})")
                else:
                    print(f"     Рейтинг не найден для товара {product_id}")
                    # Пробуем найти любые упоминания рейтинга на странице для отладки
                    try:
                        visible_text = self.driver.find_element(By.TAG_NAME, "body").text
                        rating_mentions = re.findall(r'(\d+[.,]\d+|\d+)\s*(?:из\s*5|★|зв[её]зд|rating|рейтинг)', visible_text, re.IGNORECASE)
                        if rating_mentions:
                            print(f"    Найдены упоминания рейтинга на странице: {rating_mentions[:3]}")
                    except:
                        pass
            
                # Убеждаемся, что рейтинг сохранен в правильном формате
                if product_data.get("rating") is not None:
                    # Преобразуем в float для точности
                    try:
                        rating_val = float(product_data["rating"])
                        product_data["rating"] = rating_val
                        print(f"     Рейтинг установлен в product_data: {product_data['rating']}")
                    except Exception as e:
                        print(f"    Ошибка при преобразовании рейтинга: {e}, значение: {product_data.get('rating')}")
                        product_data["rating"] = None
                    
                #  Количество отзывов - пробуем несколько способов
                product_data["feedbacks"] = None
                
                # Ждем загрузки динамического контента для отзывов
                try:
                    time.sleep(1)
                    # Скроллим к области с отзывами
                    self.driver.execute_script("window.scrollTo(0, 500);")
                    time.sleep(1)
                    self.driver.execute_script("window.scrollTo(0, 0);")
                    time.sleep(1)
                except:
                    pass
                
                # Способ 1: Из window.__STATE__ и window.__WB_DATA__ (рекурсивный поиск) 
                for attempt in range(2):
                    try:
                        state = self.driver.execute_script("""
                            return window.__STATE__ || window.__INITIAL_STATE__ || 
                                   window.__WB_DATA__ || window.wbData || window.data || 
                                   (window.__NEXT_DATA__ && window.__NEXT_DATA__.props && window.__NEXT_DATA__.props.pageProps) || {};
                        """)
                        if state:
                            def find_feedbacks_in_state(obj, depth=0, path=""):
                                if depth > 15:  # Увеличиваем глубину поиска
                                    return None
                                
                                if isinstance(obj, dict):
                                    # Проверяем приоритетные пути
                                    priority_paths = [
                                        ("product", "feedbacks"),
                                        ("product", "reviews"),
                                        ("product", "reviewCount"),
                                        ("product", "feedbackCount"),
                                        ("data", "product", "feedbacks"),
                                        ("productData", "feedbacks"),
                                        ("card", "feedbacks"),
                                        ("feedbacks"),
                                        ("reviews"),
                                        ("reviewCount"),
                                        ("feedbackCount"),
                                        ("totalReviews"),
                                        ("totalFeedbacks"),
                                    ]
                                    
                                    # Проверяем приоритетные пути
                                    for path_parts in priority_paths:
                                        current = obj
                                        found = True
                                        for part in path_parts:
                                            if isinstance(current, dict) and part in current:
                                                current = current[part]
                                            else:
                                                found = False
                                                break
                                        if found and current is not None:
                                            if isinstance(current, (int, float)) and current >= 0:
                                                return int(current)
                                            elif isinstance(current, str):
                                                feedbacks_match = re.search(r'(\d+)', current)
                                                if feedbacks_match:
                                                    val = int(feedbacks_match.group(1))
                                                    if val >= 0:
                                                        return val
                                    
                                    # Рекурсивный поиск по всем ключам
                                    for key, value in obj.items():
                                        key_lower = key.lower()
                                        if key_lower in ["feedbacks", "reviews", "reviewcount", "feedbackcount", 
                                                         "totalreviews", "totalfeedbacks", "count", "review_count",
                                                         "feedback_count", "отзыв", "отзывов", "total_reviews",
                                                         "total_feedbacks", "review_count", "feedback_count",
                                                         "numreviews", "numfeedbacks", "reviewnum", "feedbacknum"]:
                                            if isinstance(value, (int, float)) and value >= 0:
                                                return int(value)
                                            elif isinstance(value, str):
                                                # Пробуем извлечь число из строки
                                                feedbacks_match = re.search(r'(\d+)', value)
                                                if feedbacks_match:
                                                    val = int(feedbacks_match.group(1))
                                                    if val >= 0:
                                                        return val
                                            elif isinstance(value, dict):
                                                # Если значение - словарь, ищем внутри него
                                                nested = find_feedbacks_in_state(value, depth + 1, path + "." + key)
                                                if nested is not None:
                                                    return nested
                                        result = find_feedbacks_in_state(value, depth + 1, path + "." + key)
                                        if result is not None:
                                            return result
                                elif isinstance(obj, list):
                                    for idx, item in enumerate(obj):
                                        result = find_feedbacks_in_state(item, depth + 1, path + f"[{idx}]")
                                        if result is not None:
                                            return result
                                return None
                            
                            found_feedbacks = find_feedbacks_in_state(state)
                            if found_feedbacks is not None and found_feedbacks >= 0:
                                product_data["feedbacks"] = found_feedbacks
                                print(f"    Количество отзывов найдено в __STATE__ (попытка {attempt+1}): {found_feedbacks}")
                                break
                        if product_data["feedbacks"] is not None:
                            break
                        if attempt == 0:
                            time.sleep(1.5)
                    except Exception as e:
                        if attempt == 0:
                            time.sleep(1.5)
                
                # Способ 2: Из DOM элементов (различные селекторы) 
                if product_data["feedbacks"] is None:
                    feedback_selectors = [
                        # Специфичные селекторы для Wildberries (приоритетные)
                        "[class*='feedback__count']",
                        "[class*='review__count']",
                        "[class*='feedbacks__count']",
                        "[class*='reviews__count']",
                        "[class*='product-feedback__count']",
                        "[class*='product-review__count']",
                        "[class*='wb-feedback__count']",
                        "[class*='wb-review__count']",
                        # Общие селекторы
                        "[class*='feedback']",
                        "[class*='review']",
                        "[class*='отзыв']",
                        "[class*='feedbacks']",
                        "[class*='reviews']",
                        "[data-feedback]",
                        "[data-review]",
                        "[data-feedback-count]",
                        "[data-review-count]",
                        "[data-value]",
                        "[itemprop='reviewCount']",
                        "span[class*='feedback']",
                        "div[class*='feedback']",
                        "span[class*='review']",
                        "div[class*='review']",
                        "[aria-label*='отзыв']",
                        "[aria-label*='review']",
                        "[title*='отзыв']",
                        "[title*='review']",
                        "*[class*='feedback']",
                        "*[class*='review']",
                        # Дополнительные селекторы для Wildberries
                        "[class*='product__feedback']",
                        "[class*='card__feedback']",
                        "[class*='goods__feedback']",
                        "[class*='item__feedback']"
                    ]
                    
                    for selector in feedback_selectors:
                        try:
                            feedback_elem = self.driver.find_element(By.CSS_SELECTOR, selector)
                            # Пробуем разные способы получения количества отзывов 
                            feedback_text = (feedback_elem.get_attribute("data-feedback") or 
                                           feedback_elem.get_attribute("data-feedback-count") or
                                           feedback_elem.get_attribute("data-review") or
                                           feedback_elem.get_attribute("data-review-count") or
                                           feedback_elem.get_attribute("data-value") or
                                           feedback_elem.get_attribute("value") or
                                           feedback_elem.get_attribute("aria-label") or 
                                           feedback_elem.get_attribute("title") or
                                           feedback_elem.get_attribute("content") or
                                           feedback_elem.text or 
                                           feedback_elem.get_attribute("innerText") or
                                           feedback_elem.get_attribute("textContent") or "")
                            
                            if feedback_text:
                                # Ищем число в тексте (улучшенные паттерны)
                                feedback_patterns = [
                                    r'(\d+)\s*отзыв[ов]*',  # "123 отзывов"
                                    r'(\d+)\s*review[s]*',  # "123 reviews"
                                    r'отзыв[ов]*[:\s]*(\d+)',  # "отзывов: 123"
                                    r'review[s]*[:\s]*(\d+)',  # "reviews: 123"
                                    r'(\d+)'  # Просто число
                                ]
                                
                                for pattern in feedback_patterns:
                                    feedbacks_match = re.search(pattern, str(feedback_text), re.IGNORECASE)
                                    if feedbacks_match:
                                        val = int(feedbacks_match.group(1))
                                        if val >= 0:
                                            product_data["feedbacks"] = val
                                            print(f"    Количество отзывов найдено через селектор '{selector}': {val}")
                                            break
                                if product_data["feedbacks"] is not None:
                                    break
                        except:
                            continue
                    if product_data["feedbacks"] is not None:
                        pass  # Отзывы найдены
                    
                # Способ 3: Поиск в тексте страницы (поиск паттернов)
                if product_data["feedbacks"] is None:
                    try:
                        page_text = self.driver.page_source
                        # Паттерны: "отзывов: 123", "reviews: 123", "123 отзывов", "123 reviews"
                        feedback_patterns = [
                            r'отзыв[ов]*[:\s]*(\d+)',
                            r'review[s]*[:\s]*(\d+)',
                            r'(\d+)\s*отзыв[ов]*',
                            r'(\d+)\s*review[s]*',
                            r'data-feedback["\']?\s*[:=]\s*["\']?(\d+)',
                            r'data-review["\']?\s*[:=]\s*["\']?(\d+)',
                            r'"feedbacks":\s*(\d+)',
                            r'"reviews":\s*(\d+)',
                            r'"reviewCount":\s*(\d+)',
                            r'"feedbackCount":\s*(\d+)',
                            r'feedbackCount["\']?\s*[:=]\s*["\']?(\d+)',
                            r'reviewCount["\']?\s*[:=]\s*["\']?(\d+)'
                        ]
                        
                        for pattern in feedback_patterns:
                            matches = re.findall(pattern, page_text, re.IGNORECASE)
                            if matches:
                                try:
                                    val = int(matches[0])
                                    if val >= 0:
                                        product_data["feedbacks"] = val
                                        print(f"    Количество отзывов найдено в тексте страницы: {val}")
                                        break
                                except:
                                    pass
                    except:
                        pass
            
                # Способ 4: Поиск через JavaScript выполнение (прямой доступ к данным) 
                if product_data["feedbacks"] is None:
                    try:
                        feedbacks_js = self.driver.execute_script("""
                            // Пробуем найти количество отзывов в различных местах
                            var feedbacks = null;
                            
                            function findFeedbacks(obj, depth) {
                                if (depth > 15 || typeof obj !== 'object' || obj === null) return null;
                                
                                // Проверяем приоритетные пути
                                if (obj.product && (obj.product.feedbacks || obj.product.reviews || obj.product.reviewCount || obj.product.feedbackCount)) {
                                    var val = obj.product.feedbacks || obj.product.reviews || obj.product.reviewCount || obj.product.feedbackCount;
                                    if (typeof val === 'number' && val >= 0) return Math.floor(val);
                                    if (typeof val === 'string') {
                                        var match = val.match(/(\\d+)/);
                                        if (match) {
                                            var num = parseInt(match[1]);
                                            if (num >= 0) return num;
                                        }
                                    }
                                }
                                if (obj.data && obj.data.product && (obj.data.product.feedbacks || obj.data.product.reviews)) {
                                    var val = obj.data.product.feedbacks || obj.data.product.reviews;
                                    if (typeof val === 'number' && val >= 0) return Math.floor(val);
                                }
                                if (obj.productData && (obj.productData.feedbacks || obj.productData.reviews)) {
                                    var val = obj.productData.feedbacks || obj.productData.reviews;
                                    if (typeof val === 'number' && val >= 0) return Math.floor(val);
                                }
                                
                                // Рекурсивный поиск
                                for (var key in obj) {
                                    if (obj.hasOwnProperty(key)) {
                                        var keyLower = key.toLowerCase();
                                        if ((keyLower.includes('feedback') || keyLower.includes('review')) && 
                                            (keyLower.includes('count') || typeof obj[key] === 'number')) {
                                            if (typeof obj[key] === 'number' && obj[key] >= 0) {
                                                return Math.floor(obj[key]);
                                            } else if (typeof obj[key] === 'string') {
                                                var match = obj[key].match(/(\\d+)/);
                                                if (match) {
                                                    var val = parseInt(match[1]);
                                                    if (val >= 0) return val;
                                                }
                                            }
                                        }
                                        if (typeof obj[key] === 'object') {
                                            var result = findFeedbacks(obj[key], depth + 1);
                                            if (result !== null) return result;
                                        }
                                    }
                                }
                                return null;
                            }
                            
                            // Из window.__STATE__
                            if (window.__STATE__) {
                                feedbacks = findFeedbacks(window.__STATE__, 0);
                            }
                            
                            // Из window.__WB_DATA__
                            if (feedbacks === null && window.__WB_DATA__) {
                                feedbacks = findFeedbacks(window.__WB_DATA__, 0);
                            }
                            
                            // Из window.__INITIAL_STATE__
                            if (feedbacks === null && window.__INITIAL_STATE__) {
                                feedbacks = findFeedbacks(window.__INITIAL_STATE__, 0);
                            }
                            
                            // Из window.__NEXT_DATA__
                            if (feedbacks === null && window.__NEXT_DATA__ && window.__NEXT_DATA__.props && window.__NEXT_DATA__.props.pageProps) {
                                feedbacks = findFeedbacks(window.__NEXT_DATA__.props.pageProps, 0);
                            }
                            
                            // Из window.data
                            if (feedbacks === null && window.data) {
                                feedbacks = findFeedbacks(window.data, 0);
                            }
                            
                            // Пробуем найти в DOM через querySelector 
                            if (feedbacks === null) {
                                var feedbackElems = document.querySelectorAll('[data-feedback], [data-feedback-count], [data-review], [data-review-count], [data-value], [class*="feedback"], [class*="review"], [class*="отзыв"]');
                                for (var i = 0; i < feedbackElems.length; i++) {
                                    var elem = feedbackElems[i];
                                    // Проверяем атрибуты
                                    var feedbackAttr = elem.getAttribute('data-feedback') || 
                                                      elem.getAttribute('data-feedback-count') || 
                                                      elem.getAttribute('data-review') || 
                                                      elem.getAttribute('data-review-count') ||
                                                      elem.getAttribute('data-value') ||
                                                      elem.getAttribute('value');
                                    if (feedbackAttr) {
                                        var val = parseInt(feedbackAttr);
                                        if (!isNaN(val) && val >= 0) {
                                            feedbacks = val;
                                            break;
                                        }
                                    }
                                    // Проверяем текст элемента
                                    var text = elem.textContent || elem.innerText || '';
                                    var patterns = [
                                        /(\\d+)\\s*отзыв[ов]*/i,
                                        /(\\d+)\\s*review[s]*/i,
                                        /отзыв[ов]*[:\s]*(\\d+)/i,
                                        /review[s]*[:\s]*(\\d+)/i,
                                        /(\\d+)/
                                    ];
                                    for (var p = 0; p < patterns.length; p++) {
                                        var match = text.match(patterns[p]);
                                        if (match) {
                                            var val = parseInt(match[1]);
                                            if (!isNaN(val) && val >= 0) {
                                                feedbacks = val;
                                                break;
                                            }
                                        }
                                    }
                                    if (feedbacks !== null) break;
                                }
                            }
                            
                            // Поиск в JSON-LD структурированных данных
                            if (feedbacks === null) {
                                var jsonLdScripts = document.querySelectorAll('script[type="application/ld+json"]');
                                for (var i = 0; i < jsonLdScripts.length; i++) {
                                    try {
                                        var jsonData = JSON.parse(jsonLdScripts[i].textContent);
                                        feedbacks = findFeedbacks(jsonData, 0);
                                        if (feedbacks !== null) break;
                                    } catch(e) {}
                                }
                            }
                            
                            return feedbacks;
                        """)
                        if feedbacks_js is not None and isinstance(feedbacks_js, (int, float)) and feedbacks_js >= 0:
                            product_data["feedbacks"] = int(feedbacks_js)
                            print(f"    Количество отзывов найдено через JavaScript: {feedbacks_js}")
                    except:
                        pass
                
                # Способ 5: Дополнительный поиск в видимых элементах
                if product_data["feedbacks"] is None:
                    try:
                        # Ищем элементы, содержащие текст типа "123 отзывов", "123 reviews"
                        xpath_selectors = [
                            "//*[contains(text(), 'отзыв')]",
                            "//*[contains(text(), 'review')]",
                            "//*[contains(@class, 'feedback')]",
                            "//*[contains(@class, 'review')]",
                            "//*[@data-feedback]",
                            "//*[@data-review]",
                            "//span[contains(text(), 'отзыв')]",
                            "//div[contains(text(), 'отзыв')]",
                            "//span[contains(text(), 'review')]",
                            "//div[contains(text(), 'review')]"
                        ]
                        for xpath in xpath_selectors:
                            try:
                                all_elements = self.driver.find_elements(By.XPATH, xpath)
                                for elem in all_elements[:30]:  # Ограничиваем количество элементов
                                    try:
                                        elem_text = elem.text.strip()
                                        # Ищем паттерны типа "123 отзывов", "123 reviews"
                                        feedback_patterns = [
                                            r'(\d+)\s*отзыв[ов]*',
                                            r'(\d+)\s*review[s]*',
                                            r'отзыв[ов]*[:\s]*(\d+)',
                                            r'review[s]*[:\s]*(\d+)',
                                            r'(\d+)'  # Просто число
                                        ]
                                        for pattern in feedback_patterns:
                                            match = re.search(pattern, elem_text, re.IGNORECASE)
                                            if match:
                                                val = int(match.group(1))
                                                if val >= 0:
                                                    product_data["feedbacks"] = val
                                                    print(f"    Количество отзывов найдено в тексте элемента (XPath: {xpath[:50]}): {val}")
                                                    break
                                        if product_data["feedbacks"] is not None:
                                            break
                                    except:
                                        continue
                                if product_data["feedbacks"] is not None:
                                    break
                            except:
                                continue
                    except:
                        pass
                
                # Способ 6: Поиск в скриптах страницы
                if product_data["feedbacks"] is None:
                    try:
                        scripts = self.driver.find_elements(By.TAG_NAME, "script")
                        for script in scripts:
                            try:
                                script_content = script.get_attribute("innerHTML") or script.get_attribute("textContent") or ""
                                # Ищем паттерны типа "feedbacks": 123, "reviews": 123
                                feedback_patterns = [
                                    r'["\']feedbacks["\']\s*:\s*(\d+)',
                                    r'["\']reviews["\']\s*:\s*(\d+)',
                                    r'["\']reviewCount["\']\s*:\s*(\d+)',
                                    r'["\']feedbackCount["\']\s*:\s*(\d+)',
                                    r'feedbacks["\']?\s*[:=]\s*["\']?(\d+)',
                                    r'reviews["\']?\s*[:=]\s*["\']?(\d+)',
                                    r'reviewCount["\']?\s*[:=]\s*["\']?(\d+)',
                                    r'feedbackCount["\']?\s*[:=]\s*["\']?(\d+)',
                                ]
                                for pattern in feedback_patterns:
                                    matches = re.findall(pattern, script_content, re.IGNORECASE)
                                    if matches:
                                        val = int(matches[0])
                                        if val >= 0:
                                            product_data["feedbacks"] = val
                                            print(f"    Количество отзывов найдено в скрипте: {val}")
                                            break
                                if product_data["feedbacks"] is not None:
                                    break
                            except:
                                continue
                    except:
                        pass
                
                # Способ 7:  поиск по всему видимому тексту страницы
                if product_data["feedbacks"] is None:
                    try:
                        visible_text = self.driver.find_element(By.TAG_NAME, "body").text
                        # Улучшенные паттерны для поиска отзывов
                        feedback_patterns = [
                            r'(\d+)\s*отзыв[ов]*',  # "123 отзывов"
                            r'(\d+)\s*review[s]*',  # "123 reviews"
                            r'отзыв[ов]*[:\s]*(\d+)',  # "отзывов: 123"
                            r'review[s]*[:\s]*(\d+)',  # "reviews: 123"
                            r'всего[:\s]*(\d+)\s*отзыв',  # "всего: 123 отзыв"
                            r'(\d+)\s*комментари[ев]*',  # "123 комментариев"
                        ]
                        
                        # Ищем все совпадения и выбираем наиболее вероятное значение
                        found_feedbacks = []
                        for pattern in feedback_patterns:
                            matches = re.findall(pattern, visible_text, re.IGNORECASE)
                            for match in matches:
                                try:
                                    val = int(match)
                                    if val >= 0:
                                        found_feedbacks.append(val)
                                except:
                                    pass
                        
                        # Если нашли несколько значений, берем наибольшее 
                        if found_feedbacks:
                            # Фильтруем значения (убираем явно неправильные - слишком маленькие или большие)
                            valid_feedbacks = [f for f in found_feedbacks if 1 <= f <= 1000000]
                            if valid_feedbacks:
                                # Берем наибольшее значение 
                                val = max(valid_feedbacks)
                                product_data["feedbacks"] = val
                                print(f"    Количество отзывов найдено в видимом тексте страницы: {val}")
                    except Exception as e:
                        pass
                
                # Способ 8: Финальная попытка с дополнительным ожиданием
                if product_data["feedbacks"] is None:
                    try:
                        print(f"    Попытка финального поиска отзывов с дополнительным ожиданием...")
                        # Дополнительное ожидание и скроллинг
                        time.sleep(2)
                        # Скроллим по странице для загрузки динамического контента
                        for scroll_pos in [500, 1000, 1500, 0]:
                            self.driver.execute_script(f"window.scrollTo(0, {scroll_pos});")
                            time.sleep(0.5)
                        
                        # Повторяем поиск через JavaScript
                        feedbacks_js_final = self.driver.execute_script("""
                            var feedbacks = null;
                            
                            // Расширенный поиск в window.__STATE__ с более глубоким анализом
                            function deepFindFeedbacks(obj, depth, path) {
                                if (depth > 20 || typeof obj !== 'object' || obj === null) return null;
                                
                                // Приоритетные пути для Wildberries
                                var priorityPaths = [
                                    ['product', 'feedbacks'],
                                    ['product', 'reviews'],
                                    ['product', 'reviewCount'],
                                    ['product', 'feedbackCount'],
                                    ['data', 'product', 'feedbacks'],
                                    ['productData', 'feedbacks'],
                                    ['card', 'feedbacks'],
                                    ['feedbacks'],
                                    ['reviews'],
                                    ['reviewCount'],
                                    ['feedbackCount'],
                                    ['totalReviews'],
                                    ['totalFeedbacks']
                                ];
                                
                                for (var p = 0; p < priorityPaths.length; p++) {
                                    var current = obj;
                                    var found = true;
                                    for (var i = 0; i < priorityPaths[p].length; i++) {
                                        if (current && typeof current === 'object' && priorityPaths[p][i] in current) {
                                            current = current[priorityPaths[p][i]];
                                        } else {
                                            found = false;
                                            break;
                                        }
                                    }
                                    if (found && current !== null && current !== undefined) {
                                        var val = parseInt(current);
                                        if (!isNaN(val) && val >= 0) {
                                            return val;
                                        }
                                        if (typeof current === 'string') {
                                            var match = current.match(/(\\d+)/);
                                            if (match) {
                                                var num = parseInt(match[1]);
                                                if (num >= 0) return num;
                                            }
                                        }
                                    }
                                }
                                
                                // Рекурсивный поиск
                                for (var key in obj) {
                                    if (obj.hasOwnProperty(key)) {
                                        var keyLower = key.toLowerCase();
                                        if ((keyLower.includes('feedback') || keyLower.includes('review')) && 
                                            (keyLower.includes('count') || typeof obj[key] === 'number')) {
                                            if (typeof obj[key] === 'number' && obj[key] >= 0) {
                                                return Math.floor(obj[key]);
                                            } else if (typeof obj[key] === 'string') {
                                                var match = obj[key].match(/(\\d+)/);
                                                if (match) {
                                                    var val = parseInt(match[1]);
                                                    if (val >= 0) return val;
                                                }
                                            }
                                        }
                                        if (typeof obj[key] === 'object') {
                                            var result = deepFindFeedbacks(obj[key], depth + 1, path + '.' + key);
                                            if (result !== null) return result;
                                        }
                                    }
                                }
                                return null;
                            }
                            
                            // Пробуем все возможные источники
                            var sources = [
                                window.__STATE__,
                                window.__INITIAL_STATE__,
                                window.__WB_DATA__,
                                window.__NEXT_DATA__ && window.__NEXT_DATA__.props && window.__NEXT_DATA__.props.pageProps,
                                window.data,
                                window.wbData
                            ];
                            
                            for (var s = 0; s < sources.length; s++) {
                                if (sources[s]) {
                                    feedbacks = deepFindFeedbacks(sources[s], 0, '');
                                    if (feedbacks !== null) break;
                                }
                            }
                            
                            return feedbacks;
                        """)
                        
                        if feedbacks_js_final is not None and isinstance(feedbacks_js_final, (int, float)) and feedbacks_js_final >= 0:
                            product_data["feedbacks"] = int(feedbacks_js_final)
                            print(f"    Количество отзывов найдено в финальной попытке: {feedbacks_js_final}")
                    except Exception as e:
                        pass
                
                # Убеждаемся, что отзывы установлены (None если не найдены)
                if product_data.get("feedbacks") is None:
                    product_data["feedbacks"] = None
                
                # Отладочный вывод отзывов
                if product_data["feedbacks"] is not None:
                    print(f"    Количество отзывов найдено: {product_data['feedbacks']} (тип: {type(product_data['feedbacks'])})")
                else:
                    print(f"    Количество отзывов не найдено для товара {product_id}")
            
                # Для совместимости с кодом
                product_data["link"] = product_data.get("url", product_url)
                product_data["seller_link"] = product_data.get("seller_url", None)
                product_data["stock"] = product_data.get("quantity", None)
                product_data["reviews"] = product_data.get("feedbacks", None)
                
                time.sleep(random.uniform(1, 2))  # Задержка между товарами
                return product_data
                
            except (InvalidSessionIdException, WebDriverException) as e:
                print(f"     Ошибка сессии браузера для товара {product_id}: {e}")
                if retry_count < max_retries - 1:
                    print(f"    Попытка переподключения ({retry_count + 1}/{max_retries})...")
                    self._reconnect_driver()
                    retry_count += 1
                    time.sleep(2)
                    continue
                else:
                    print(f"     Не удалось переподключиться после {max_retries} попыток")
                    return None
            except Exception as e:
                print(f"    Ошибка при парсинге товара {product_id}: {e}")
                import traceback
                traceback.print_exc()
                if retry_count < max_retries - 1:
                    retry_count += 1
                    time.sleep(2)
                    continue
                else:
                    return None
        
        return None

    def parse_all_products(self, query, max_pages=2):
        """Парсинг всех товаров по запросу"""
        all_products = []
        
        try:
            # Проверяем валидность сессии перед использованием
            if not self._check_session():
                print("     Сессия потеряна, переподключаемся...")
                self._reconnect_driver()
            
            print("Заходим на главную страницу...")
            self.driver.get(self.base_url)
            time.sleep(random.uniform(2, 3))
            
            for page in range(1, max_pages + 1):
                print(f"\nПарсинг страницы {page}...")
                
                products = self.get_products_from_page(query, page)
                print(f"После get_products_from_page получено товаров: {len(products) if products else 0}")
                
                if not products:
                    print("Товары не найдены, остановка")
                    break
                
                print(f"Найдено товаров: {len(products)}")
                
                # Парсим детали каждого товара
                for idx, p in enumerate(products, 1):
                    # Извлекаем ID товара
                    product_id = None
                    if isinstance(p, dict):
                        product_id = p.get("id") or p.get("nmId") or p.get("nm_id")
                        if product_id:
                            product_id = str(product_id).strip()
                    elif isinstance(p, (int, str)):
                        product_id = str(p).strip()
                    
                    if not product_id or product_id == "None" or product_id == "":
                        print(f"  Пропуск товара {idx}: ID не найден, данные: {p}")
                        continue
                    
                    print(f"\n[{idx}/{len(products)}] Парсинг товара {product_id}...")
                    product_details = self.get_product_details(product_id)
                    
                    if product_details:
                        print(f"   Данные товара {product_id} получены")
                        # Проверяем рейтинг перед добавлением
                        if product_details.get("rating") is not None:
                            print(f"   Рейтинг в product_details: {product_details.get('rating')} (тип: {type(product_details.get('rating'))})")
                        else:
                            print(f"   Рейтинг отсутствует в product_details для товара {product_id}")
                        #  ДОБАВЛЕНИЕ В ОБЩИЙ СПИСОК
                        all_products.append(product_details)
                    else:
                        print(f"   Не удалось получить данные товара {product_id}")
                
                if page < max_pages:
                    time.sleep(random.uniform(3, 5))
                    
        except Exception as e:
            print(f"Ошибка при парсинге: {e}")
            import traceback
            traceback.print_exc()
        finally:
            if self.driver:
                self.driver.quit()
        
        return all_products
    
    def save_to_xlsx(self, products, filename="wb_catalog.xlsx"):
        """Сохранение товаров в Excel"""
        wb = Workbook()
        ws = wb.active
        ws.title = "Товары"
        
        headers = [
            "Ссылка на товар",
            "Артикул",
            "Название",
            "Цена",
            "Описание",
            "Ссылки на изображения",
            "Характеристики",
            "Название селлера",
            "Ссылка на селлера",
            "Размеры",
            "Остатки",
            "Рейтинг",
            "Количество отзывов",
            "Страна производства"
        ]
        ws.append(headers)
        
        for cell in ws[1]:
            cell.font = Font(bold=True)
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

        for p in products:
            # Обработка названия - очистка от проблемных символов для Excel
            name = p.get("name")
            if name:
                # Преобразуем в строку и очищаем
                name = str(name).strip()
                # Удаляем только действительно проблемные символы (контрольные символы)
                name = re.sub(r'[\x00-\x08\x0B-\x0C\x0E-\x1F]', '', name)
            else:
                name = ""
            
            # Преобразуем характеристики из JSON в читаемый формат
            characteristics_text = ""
            try:
                char_json = p.get("characteristics") or ""
                if char_json and isinstance(char_json, str) and char_json.strip().startswith("["):
                    char_list = json.loads(char_json)
                    if isinstance(char_list, list) and len(char_list) > 0:
                        # Форматируем как "Название: Значение "
                        char_parts = [f"{item.get('name', '')}: {item.get('value', '')}" for item in char_list if item.get('name') and item.get('value')]
                        characteristics_text = " | ".join(char_parts)
                elif char_json:
                    characteristics_text = str(char_json)
            except:
                characteristics_text = str(p.get("characteristics") or "")
            
            # Обработка рейтинга - сохраняем без округления, с запятой или целое
            rating = p.get("rating")
            print(f"    DEBUG: Рейтинг для товара '{name[:30]}...': {rating} (тип: {type(rating)})")
            if rating is not None:
                # Преобразуем в float для точности
                try:
                    rating = float(rating)
                    # Если целое число (например, 5.0), сохраняем как int
                    if rating == int(rating):
                        rating = int(rating)
                    # Иначе сохраняем как float (с точкой, не запятой, так как Excel использует точку)
                    # Но для отображения в Excel можно использовать запятую через форматирование
                    print(f"    DEBUG: Рейтинг после обработки: {rating} (тип: {type(rating)})")
                except Exception as e:
                    print(f"    DEBUG: Ошибка при преобразовании рейтинга: {e}, значение: {rating}")
                    rating = ""
            else:
                print(f"    DEBUG: Рейтинг None, устанавливаем пустую строку")
                rating = ""
            
            ws.append([
                p.get("link") or "",
                p.get("article") or "",
                name,
                p.get("price") if p.get("price") is not None else "",
                p.get("description") or "",
                p.get("images") or "",
                characteristics_text,
                p.get("seller_name") or "",
                p.get("seller_link") or "",
                p.get("sizes") or "",
                p.get("stock") if p.get("stock") is not None else "",
                rating,
                p.get("reviews") if p.get("reviews") is not None else "",
                p.get("country") or ""
            ])

        # Автоподбор ширины колонок
        for col in ws.columns:
            max_length = 0
            col_letter = col[0].column_letter
            for cell in col:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            adjusted_width = min(max_length + 2, 50)
            ws.column_dimensions[col_letter].width = adjusted_width
        
        wb.save(filename)
        print(f"Данные сохранены в {filename}")

    def filter_products(self, input_file="wb_catalog.xlsx", output_file="wb_filtered.xlsx"):
        """Фильтрация товаров по критериям: рейтинг >= 4.5, цена <= 10000, страна = Россия"""
        import re
        from openpyxl import load_workbook, Workbook
        from openpyxl.styles import Font, Alignment
        
        def to_float(v, default=None):
            """Преобразует '10 990', '4,7', '10990₽' -> float."""
            if v is None:
                return default
            if isinstance(v, (int, float)):
                return float(v)
            s = str(v).strip()
            if not s:
                return default
            s = s.replace('\u00a0', ' ')
            s = s.replace(' ', '')
            s = s.replace(',', '.')
            s = re.sub(r'[^0-9.\-]', '', s)
            if s in ('', '.', '-', '-.'):
                return default
            try:
                return float(s)
            except ValueError:
                return default

        def norm_header(h):
            return str(h).strip().lower() if h is not None else ""

        if not os.path.exists(input_file):
            print(f"ОШИБКА: Файл '{input_file}' не найден.")
            return

        print(f"\n{'='*60}")
        print("Запускаю фильтрацию товаров...")
        print(f"{'='*60}")

        wb = load_workbook(input_file)
        ws = wb.active

        # Проверяем, что файл не пустой
        if ws.max_row < 2:
            print(f" ОШИБКА: В файле '{input_file}' нет данных (только заголовки)")
            return

        raw_headers = [cell.value for cell in ws[1]]
        headers = [norm_header(h) for h in raw_headers]
        
        print(f"Найдено колонок: {len(headers)}")
        print(f"Найдено строк данных: {ws.max_row - 1}")

        # Ищем нужные колонки
        need = {
            'Цена': ['цена', 'price'],
            'Рейтинг': ['рейтинг', 'rating'],
            'Страна': ['страна производства', 'страна', 'country', 'country of origin'],
            'Характеристики': ['характеристики', 'characteristics'],
        }

        idx = {}
        for key, variants in need.items():
            found = None
            for v in variants:
                if v in headers:
                    found = headers.index(v)
                    break
            if found is None:
                print(f"ПРЕДУПРЕЖДЕНИЕ: Не найдена колонка '{key}'. Фильтрация может работать некорректно.")
                idx[key] = -1
            else:
                idx[key] = found
                print(f"Найдена колонка '{key}' на позиции {found}")

        price_idx = idx.get('Цена', -1)
        rating_idx = idx.get('Рейтинг', -1)
        country_idx = idx.get('Страна', -1)
        characteristics_idx = idx.get('Характеристики', -1)

        def is_russia(country_value, characteristics_json=None):
            """
            Проверяет, что страна производства относится к России
            Поддержка: Россия, РФ, Russian Federation, Russian, RU
            """
            # Сначала проверяем отдельную колонку со страной
            if country_value:
                country_str = str(country_value).strip().lower()
                if any(x in country_str for x in [
                    "россия",
                    "рф",
                    "russia",
                    "russian",
                    "russian federation",
                    "ru"
                ]):
                    return True
                # Если страна указана, но это не Россия, возвращаем False
                if country_str and country_str not in ["", "none", "null"]:
                    return False
            
            # Если колонка со страной не найдена или пустая, проверяем характеристики
            if characteristics_json and str(characteristics_json).strip().startswith('['):
                try:
                    char_list = json.loads(characteristics_json)
                    for item in char_list:
                        name = item.get("name", "").lower()
                        value = item.get("value", "").lower()

                        if "страна" in name:
                            if any(x in value for x in [
                                "россия",
                                "рф",
                                "russia",
                                "russian",
                                "russian federation",
                                "ru"
                            ]):
                                return True
                            else:
                                return False
                except:
                    pass

            # Если ничего не найдено, считаем что не Россия (строгая фильтрация)
            return False

        filtered_rows = [raw_headers]
        total_rows = 0
        skipped_bad = 0
        skipped_reason = {"rating": 0, "price": 0, "country": 0}

        for row in ws.iter_rows(min_row=2, values_only=True):
            total_rows += 1

            price = to_float(row[price_idx] if price_idx >= 0 else None, default=None)
            rating = to_float(row[rating_idx] if rating_idx >= 0 else None, default=None)
            country = row[country_idx] if country_idx >= 0 else None
            characteristics = row[characteristics_idx] if characteristics_idx >= 0 else None

            # Критерии фильтрации
            # Пропускаем товары с рейтингом < 4.5
            if rating is not None and rating < 4.5:
                skipped_reason["rating"] += 1
                continue

            # Пропускаем товары с ценой > 10000
            if price is not None and price > 10000:
                skipped_reason["price"] += 1
                continue
            
            # Проверяем страну (сначала из отдельной колонки, потом из характеристик)
            if not is_russia(country, characteristics):
                skipped_reason["country"] += 1
                continue
            
            # Товар прошел все фильтры
            filtered_rows.append(list(row))

        # Проверяем, есть ли отфильтрованные товары
        if len(filtered_rows) <= 1:
            print(f"\n{'='*60}")
            print(" ВНИМАНИЕ: Нет товаров, прошедших фильтрацию!")
            print(f"{'='*60}")
            print("Все товары были отфильтрованы по критериям:")
            print(f"  - Рейтинг >= 4.5")
            print(f"  - Цена <= 10000")
            print(f"  - Страна = Россия")
            print(f"{'='*60}\n")
            return

        wb_new = Workbook()
        ws_new = wb_new.active
        ws_new.title = "Отфильтрованные товары"

        for r in filtered_rows:
            ws_new.append(r)

        for cell in ws_new[1]:
            cell.font = Font(bold=True)
            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

        # Автоподбор ширины колонок
        for column in ws_new.columns:
            max_length = 0
            col_letter = column[0].column_letter
            for cell in column:
                if cell.value is None:
                    continue
                max_length = max(max_length, len(str(cell.value)))
            ws_new.column_dimensions[col_letter].width = min(max_length + 2, 50)

        # Сохраняем файл
        try:
            wb_new.save(output_file)
            print(f" Файл успешно сохранён: {output_file}")
        except Exception as e:
            print(f" ОШИБКА при сохранении файла: {e}")
            import traceback
            traceback.print_exc()
            return

        print(f"\n{'='*60}")
        print("РЕЗУЛЬТАТЫ ФИЛЬТРАЦИИ:")
        print(f"{'='*60}")
        print(f"Всего строк товаров: {total_rows}")
        print(f"Строк с некорректными данными пропущено: {skipped_bad}")
        print(f"Пропущено по рейтингу (< 4.5): {skipped_reason['rating']}")
        print(f"Пропущено по цене (> 10000): {skipped_reason['price']}")
        print(f"Пропущено по стране (не Россия): {skipped_reason['country']}")
        print(f" Отфильтровано товаров: {len(filtered_rows) - 1}")
        print(f" Результат сохранён в: {output_file}")
        print(f"{'='*60}\n")
        
        # Проверяем, что файл действительно создан
        if os.path.exists(output_file):
            file_size = os.path.getsize(output_file)
            print(f" Файл создан, размер: {file_size} байт")
        else:
            print(f" ВНИМАНИЕ: Файл {output_file} не найден после сохранения!")


if __name__ == "__main__":
    parser = WildberriesParser(headless=False)

    query = "пальто из натуральной шерсти"
    
    print("Начинаю парсинг товаров...")
    products = parser.parse_all_products(query, max_pages=2)
    
    print(f"\nВсего товаров собрано: {len(products)}")
    
    if products:
        parser.save_to_xlsx(products)
        print("Парсинг завершён успешно")
        
        # Автоматически запускаем фильтрацию
        parser.filter_products()
    else:
        print("Товары не найдены")