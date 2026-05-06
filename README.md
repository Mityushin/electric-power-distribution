# Electric Power Distribution

Проект для работы со схемами и материалами по распределению электропитания.

## Содержимое
- `power_distribution_app/` — основное приложение
- `viewer.py`, `serve.py` — вспомогательные скрипты
- `shapes/` и `Набор электрика для visio/` — ресурсы/фигуры

## Быстрый старт
1. Установите зависимости:

```bash
python3 -m pip install openpyxl
```

2. Запуск unified-приложения:

```bash
# backend (обычный режим)
python3 -m power_distribution_app serve

# backend + авто-перезапуск Python при изменении .py
python3 -m power_distribution_app serve --reload

# статическая сборка panel.html
python3 -m power_distribution_app build
```

## Git
Репозиторий инициализирован, базовые игноры добавлены.
