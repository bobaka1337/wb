from __future__ import annotations

def filter_products( input_file="wb_catalog.xlsx", output_file="wb_filtered.xlsx"):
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
