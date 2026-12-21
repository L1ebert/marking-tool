# Сборка EXE

Обычная поставка — переносная папка с своим Python, без EXE. Так программа открывается быстрее.

Если всё же нужен EXE:

1. Установите Python 3.12 с python.org.
2. Установите библиотеки из `requirements.txt` и PyInstaller.
3. Соберите один файл программы. Рядом положите `google_apps_script.gs`.
4. В сборку должны войти tkinter, Pillow, PyMuPDF, zxing-cpp, openpyxl, qrcode, reportlab.
5. Проверка: `программа.exe --selftest отчёт.txt`.

Облачная база не требует отдельной библиотеки Google: вход и таблица идут через стандартную библиотеку Python.
