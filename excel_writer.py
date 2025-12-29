from __future__ import annotations

import json
import re

from openpyxl import Workbook
from openpyxl.styles import Font, Alignment


def save_to_xlsx(products, filename="wb_catalog.xlsx"):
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
        print(f"    DEBUG: Рейтинг для товара '{name[:5]}...': {rating} (тип: {type(rating)})")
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
