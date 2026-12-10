# Скрепыш++

Утилита для инвентаризации файлов: обходит папку, извлекает метаинформацию о каждом файле и складывает её в базу SQLite.

## Структура

```
sp.py             точка входа: интро, сбор, сохранение, вывод
letopisec.py      Летописец: обход, слияние метаданных, работа с SQLite
info.py           извлечение метаинформации по форматам
vseved.py         Всевед: рекурсивный обход папки
settings.py       пути: DATADIR и DB_PATH
intro.py          баннер при запуске
make_testdata.py  генератор тестовых файлов в testdata/
export_csv.py     выгрузка таблицы letopisec в letopisec.csv
```

## Установка

```
uv venv
uv pip install -r requirements.txt
```

## Запуск

```
.venv/bin/python sp.py
```

Для тестового набора:

```
.venv/bin/python make_testdata.py
.venv/bin/python sp.py
```

Посмотреть базу в CSV:

```
.venv/bin/python export_csv.py
```

## Поддерживаемые форматы

| Категория | Форматы | Библиотека |
|---|---|---|
| Изображения | jpg, jpeg, png, gif, webp | Pillow |
| Видео | mp4, mkv, mov, avi, webm | PyAV |
| Офисные документы | docx, xlsx, pptx | python-docx, openpyxl, python-pptx |
| Текстовые документы | txt, rtf | stdlib |
| PDF | pdf | pypdf |
| HTML | html | beautifulsoup4 + lxml |

## База данных

Одна таблица `letopisec`. Каждый файл - одна запись (`path UNIQUE`), неприменимые поля остаются `NULL`. При каждом запуске таблица очищается и заполняется заново, поэтому дублей и устаревших записей нет.
