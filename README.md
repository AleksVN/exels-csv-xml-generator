# Data Logic Automation Example

Приклад розділений на 2 частини:

1. **Python** оновлює `Import.xlsx` цінами з `Price.xlsx`, рахує `Старая цена = Цена × 1.10`, фарбує рядки та генерує CSV.
2. **PHP** читає підготовлений CSV-файл і потоково генерує XML для маркетплейсів.

---

## Структура папок на Windows

Створити каталоги:

```text
C:\data-logic\import
C:\data-logic\price
C:\data-logic\export
C:\data-logic\scripts
```

Розмістити файли:

```text
C:\data-logic\import\import_final_clean_marketplace.xlsx
C:\data-logic\price\price_final_2_sheets.xlsx
```

Скрипти:

```text
C:\data-logic\scripts\update_import_from_price.py
C:\data-logic\scripts\generate_marketplace_xml.php
```

---

# 1. Оновлення Excel через Python

## Встановлення залежностей

```bash
py -m pip install pandas openpyxl
```

## Запуск

```bash
py scripts\update_import_from_price.py --base-dir C:\data-logic
```

## Результат

Після виконання буде створено:

```text
C:\data-logic\export\import_updated.xlsx
C:\data-logic\export\products.csv
```

## Статуси рядків

| Статус    | Опис                                                             |
| --------- | ---------------------------------------------------------------- |
| changed   | Ціна змінилася, рядок зафарбовується зеленим                     |
| same      | Ціна не змінилася, рядок зафарбовується світло-зеленим           |
| not_found | Товар не знайдено в прайсі, рядок зафарбовується світло-червоним |

---

# 2. Генерація XML через PHP

## Вимоги

```text
PHP 8.0+
```

## Запуск

```bash
php scripts\generate_marketplace_xml.php
```

## Результат

Буде створено файл:

```text
C:\data-logic\export\products.xml
```

---

# Схема обробки

```text
price_final_2_sheets.xlsx
                ↓
update_import_from_price.py
                ↓
import_updated.xlsx
                ↓
products.csv
                ↓
generate_marketplace_xml.php
                ↓
products.xml
```

---

# Оптимізація

## Python

* Прайс (`price_final_2_sheets.xlsx`) читається в режимі `read_only=True`.
* Імпорт обробляється порціями через параметр `--chunk-size`.
* Значення за замовчуванням: `1000` рядків.
* Розмір чанка можна змінювати без зміни коду. (py scripts\update_import_from_price.py --base-dir C:\data-logic --chunk-size <int>)

## PHP

* PHP не працює безпосередньо з XLSX.
* XML генерується з файлу `products.csv`.

---

# Локальний запуск з іншої директорії

Python:

```bash
py scripts\update_import_from_price.py --base-dir D:\catalog-import
```

Для PHP достатньо змінити значення змінної:

```php
$baseDir = 'D:/catalog-import';
```

у файлі:

```text
scripts/generate_marketplace_xml.php
```
