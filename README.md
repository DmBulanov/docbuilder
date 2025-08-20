# DocBuilder

Веб-приложение для генерации документов на основе шаблонов Word (.docx) с использованием Flask и Python.

## Возможности

- Заполнение форм пошагово
- Предварительный просмотр документа в реальном времени
- Генерация DOCX файлов с подстановкой данных
- Динамическое управление приложениями (раздел "Приложения")
- Автосохранение данных при навигации

## Технологии

- **Backend**: Flask, Python 3.8+
- **Шаблоны**: Jinja2, python-docx
- **Frontend**: HTML, CSS, JavaScript
- **База данных**: Сессии Flask (в памяти)

## Установка

1. Клонируйте репозиторий:
```bash
git clone https://github.com/YOUR_USERNAME/docbuilder.git
cd docbuilder
```

2. Создайте виртуальное окружение:
```bash
python -m venv venv
```

3. Активируйте виртуальное окружение:
```bash
# Windows
venv\Scripts\activate

# Linux/Mac
source venv/bin/activate
```

4. Установите зависимости:
```bash
pip install -r requirements.txt
```

5. Запустите приложение:
```bash
python app.py
```

Приложение будет доступно по адресу: http://localhost:5000

## Структура проекта

