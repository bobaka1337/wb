# -*- coding: utf-8 -*-

from __future__ import annotations

import argparse

from parser import WildberriesParser


def parse_args():
    p = argparse.ArgumentParser()
    p.add_argument("--query", default="пальто из натуральной шерсти")
    p.add_argument("--pages", type=int, default=2)
    p.add_argument("--headless", action="store_true")
    p.add_argument("--out", default="wb_catalog.xlsx")
    p.add_argument("--out_filtered", default="wb_filtered.xlsx")
    return p.parse_args()


def main():
    args = parse_args()

    parser = WildberriesParser(headless=args.headless)

    print("Начинаю парсинг товаров...")
    products = parser.parse_all_products(args.query, max_pages=args.pages)
    print(f"\nВсего товаров собрано: {len(products)}")

    if not products:
        print("Товары не найдены")
        return

    parser.save_to_xlsx(products, filename=args.out)
    print("Парсинг завершён успешно")

    # Автоматически запускаем фильтрацию
    parser.filter_products(input_file=args.out, output_file=args.out_filtered)


if __name__ == "__main__":
    main()
