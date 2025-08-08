import calendar
from datetime import datetime, date, timedelta
from openpyxl.styles import Font, Border, Side
import locale
from openpyxl.worksheet.page import PageMargins
import openpyxl
import requests
import os

#для exe файла pip install auto-py-to-exe -> auto-py-to-exe запуск графического интерфейса
locale.setlocale(locale.LC_TIME, 'ru_RU.UTF-8')
# Генерация выходных дней
def get_saturdays_and_sundays(request_year):
    saturdays = []
    sundays = []
    for month in range(1, 13):
        for week_day in calendar.Calendar().itermonthdays4(request_year, month):
            y, m, d, wday = week_day
            if wday == 5:  # Saturday
                saturdays.append(date(y, m, d))
            elif wday == 6:  # Sunday
                sundays.append(date(y, m, d))

    # Список непереносимых праздников (без учёта переносов)
    fixed_holidays = [
        date(request_year, 1, 1),  # Новый год
        date(request_year, 1, 2),
        date(request_year, 1, 3),
        date(request_year, 1, 4),
        date(request_year, 1, 5),
        date(request_year, 1, 6),
        date(request_year, 1, 7),
        date(request_year, 1, 8),
        date(request_year, 2, 23),  # День защитника Отечества
        date(request_year, 3, 8),   # Международный женский день
        date(request_year, 5, 1),   # Праздник весны и труда
        date(request_year, 5, 2),
        date(request_year, 5, 3),
        date(request_year, 5, 4),
        date(request_year, 5, 5),
        date(request_year, 5, 6),
        date(request_year, 5, 7),
        date(request_year, 5, 8),
        date(request_year, 5, 9),
        date(request_year, 6, 12),  # День России
        date(request_year, 11, 4),  # День народного единства
    ]

    # Форматируем даты
    generated_dates = [d for d in fixed_holidays]
    # Удаляем дубликаты
    generated_dates = sorted(list(set(generated_dates + saturdays + sundays)))

    print(f"Сгенерировано {len(generated_dates)} дат.")
    return generated_dates

def is_holiday(date_obj, holiday_dates):
    return date_obj in holiday_dates

def get_next_workday(date_obj, holiday_dates):
    delta = timedelta(days=1)
    while True:
        date_obj += delta
        if is_holiday(date_obj, holiday_dates):
            return date_obj

def get_prev_workday(date_obj, holiday_dates):
    delta = timedelta(days=-1)
    while True:
        date_obj += delta
        if is_holiday(date_obj, holiday_dates):
            return date_obj

def download_and_save_calendar(calendar_url, request_year):
    """
    Пытается загрузить календарь с указанного URL.
    Если не получилось — проверяет локальный файл.
    Если и его нет — генерирует выходные с помощью get_saturdays_and_sundays().
    Возвращает список дат в формате YYYY-MM-DD.
    """
    filename = f"Производственный_календарь_{request_year}.txt"

    try:
        # Попробуем загрузить файл по URL
        print(f"Пытаемся загрузить календарь с {calendar_url}")
        response = requests.get(calendar_url)
        response.raise_for_status()

        # Сохраняем файл
        with open(filename, 'w', encoding='utf-8') as f:
            f.write(response.text)

        # Читаем содержимое
        lines = [line.strip() for line in response.text.splitlines() if line.strip()]
        if not lines:
            raise ValueError("Файл пустой")

        # Форматируем даты
        dates = [datetime.strptime(line.replace('.', '-'), "%Y-%m-%d").date() for line in lines]
        print(f"Календарь успешно загружен и сохранён как '{filename}'.")
        return dates

    except Exception as e:
        print(f"Ошибка загрузки файла: {e}")

    # Если загрузка не удалась — проверим локальный файл
    try:
        if os.path.exists(filename):
            with open(filename, 'r', encoding='utf-8') as f:
                content = f.read()
            lines = [line.strip() for line in content.splitlines() if line.strip()]
            if not lines:
                raise ValueError("Локальный файл пустой")
            dates = [datetime.strptime(line.replace('.', '-'), "%Y-%m-%d").date() for line in lines]
            print(f"Используем локальный файл '{filename}'.")
            return dates
    except Exception as e:
        print(f"Ошибка чтения локального файла: {e}")

    # Если всё не сработало — генерируем выходные
    print("Генерируем даты выходных...")
    return get_saturdays_and_sundays(request_year)




def format_table_for_print(file_path):
    """ Приводит таблицу к печатному виду во всех листах Excel-файла."""
    try:
        # Загружаем рабочую книгу
        workbook = openpyxl.load_workbook(filename=file_path)

        # Размер шрифта
        font_size = 10
        for sheet_name in workbook.sheetnames:
            sheet = workbook[sheet_name]
            # Устанавливаем поля страницы
            margins = PageMargins(
                left = 0.5 / 2.54,       # Левое поле (1.5 см, деленное на коэффициент перевода сантиметров в дюймы)
                right = 0.5 / 2.54,      # Правое поле
                top = 1 / 2.54,          # Верхнее поле
                bottom = 1 / 2.54        # Нижнее поле
            )
            #sheet.page_setup.print_area = '$A:$G'
            sheet.page_margins = margins
            sheet.paperSize = '9' # A4

            for row_idx in range(3, sheet.max_row + 1):  # Начинаем с строки 3
                for col_idx in range(1, 8):  # Столбцы A-G (1-7)
                    cell = sheet.cell(row=row_idx, column=col_idx)
                    cell.font = Font(size=font_size)

            # Получаем последнюю строку с данными
            max_row = sheet.max_row
            min_col=1
            max_col=7
            border_style='thin'
            color='000000'
            thin_border = Border(
                left=Side(border_style=border_style, color=color),
                right=Side(border_style=border_style, color=color),
                top=Side(border_style=border_style, color=color),
                bottom=Side(border_style=border_style, color=color)
            )

            for row in range(1, max_row + 1):
                for col in range(min_col, max_col + 1):
                    cell = sheet.cell(row=row, column=col)
                    cell.border = thin_border

        # Сохраняем изменения обратно в тот же файл
        workbook.save(file_path)

    except Exception as e:
        print(f"Ошибка: {e}")


def creating_a_excel_table_of_patients(data_of_patients):
    patients_info = sorted(data_of_patients[0], key=lambda x: x[4])#Сортировка по участкам
    report_date = data_of_patients[1]#Дата отчета
    service_areas = data_of_patients[2]#участки
    holiday_dates = data_of_patients[3]#даты выходных



    report_wb = openpyxl.Workbook()#Создаем рабочую книгу
    calendar_days = []
    # Получаем все даты в месяце и году
    for day in range(1, 32):  # Максимум 31 день
        try:
            dt = date(report_date.year, report_date.month, day)
            if dt not in holiday_dates:  # Не выходной и не праздник
                calendar_days.append(dt)
        except ValueError:
            break  # Защита от дней, которые не существуют (например, 31 февраля)

    for i, sheet in enumerate(service_areas):

        head = ["Дневник работы участковой медсестры " + str(sheet) + " участок " + str(report_date.strftime('%B')) + " " +str(report_date.year) + " ДГП 44"]
        columns = ["№", "ФИО", "Возраст", "Адрес", "Телефон", "Дата рожд", "Примечание"]
        if i == 0:#Если это первый лист
            ws = report_wb.active
            ws.title = "Участок" + str(sheet)
            
        else:#Если не первый лист
            curr_sheet = report_wb.create_sheet("Участок" + str(sheet))
            ws = report_wb[curr_sheet.title]

        ws.append(head)# Заголовок таблицы
        ws.merge_cells('A1:G1')
        ws.append(columns)# Заголовки столбцов
        #Делаем ширину столбцов
        ws.column_dimensions['A'].width = 3
        ws.column_dimensions['B'].width = 10
        ws.column_dimensions['C'].width = 6
        ws.column_dimensions['D'].width = 29
        ws.column_dimensions['E'].width = 10
        ws.column_dimensions['F'].width = 10
        ws.column_dimensions['G'].width = 11
        for dt in calendar_days:
            cnt = 1#Счетчик пациентов
            dt_str = dt.strftime("%Y-%m-%d")
            # Вставляем строку с датой
            ws.append(["", f"{dt_str}"])
            for info in patients_info:# По всем пациентам
                if info[4] == sheet:#
                    cnt_patronage = 1#Счетчик патронажа
                    for patient_dt in info[5:]:
                        if patient_dt.month == report_date.month and patient_dt.year == report_date.year and patient_dt == dt:
                            #Вычисление возраста ребенка
                            match cnt_patronage:
                                case 1:
                                    months = "14 дн"
                                case 2:
                                    months = "21 дн"
                                case 3:
                                    months = "1 мес"
                                case 4:
                                    months = "1,5 мес"
                                case 5:
                                    months = "2 мес"
                                case 6:
                                    months = "2,5 мес"
                            if cnt_patronage > 6:#Дальше идет прибавка месяца поэтому просто прибавляем +1 месяц. Это -3 от текущего счетчика
                                months = str(cnt_patronage - 3) + " мес"

                            fio = info[0].split()[0]#Фамилия
                            address = info[3]#Адрес пациента
                            age = info[1].date()#Dата рождения
                            phone = info[2]#Телефон
                            ws.append([cnt, fio, months, address, phone, age])
                            cnt += 1
                        cnt_patronage += 1
            # Вставляем 3 пустые строки
            for _ in range(3):
                ws.append([cnt])
                cnt += 1


    output_file = f"{report_date.month}.{report_date.year}.xlsx"
    
    report_wb.save(output_file)
    return output_file

def read_excel_and_filling_in_data(filename, sheet_name, report_date):
    """
    Читает книгу Excel и возвращает таблица, дата отчета, участки.

    Args:
        filename (str): Путь к файлу Excel.
        sheet_name (str): Имя листа в книге.
        report_date: ячейнка где записана дата для составления графика на дату
    """


    table_of_patients = []
    service_areas = set()#участок обслуживания
    try:
        workbook = openpyxl.load_workbook(filename, data_only=True)
        sheet = workbook[sheet_name]
        report_date = datetime(int(workbook.active[report_date].value.split('.')[1]), int(workbook.active[report_date].value.split('.')[0]), 1)#Дата отчета
        calendar_url = f"http://xmlcalendar.ru/data/ru/{report_date.year}/calendar.txt"
        request_year = report_date.year
        holiday_dates = download_and_save_calendar(calendar_url, request_year)
        #min_col (int) – smallest column index (1-based index)
        #min_row (int) – smallest row index (1-based index)
        #max_col (int) – largest column index (1-based index)
        #max_row (int) – largest row index (1-based index)
        #values_only (bool) – whether only cell values should be returned
        for row in sheet.iter_rows(min_row=4, min_col=2):#Считываем данные о пациентах
            row_values = [cell.value for cell in row if cell.value is not None]
            if len(row_values) >= 6:  # Проверяем, что минимум 6 значений
                for i in range(5, len(row_values)):
                    dt = row_values[i]
                    dt = dt.date()
                    row_values[i] = dt#приводим все даты к типу date()
                    if dt.year == report_date.year:
                        if dt in holiday_dates:#
                            next_day = get_next_workday(dt, holiday_dates)#если выходной то берем следующий рабочий день
                            prev_day = get_prev_workday(dt, holiday_dates)#если выходной и следующий рабочий день в следующем месяце то берем предыдущий рабочий день
                            if next_day.month == dt.month:
                                row_values[i] = next_day#если следующий рабочий день в этом месяце то берем его
                            else:
                                row_values[i] = prev_day#если следующий рабочий день в следующем месяце то берем предыдущий рабочий день

                table_of_patients.append(row_values)
                service_areas.add(row_values[4])#Составляем зоны обслуживания
        sorted_service_areas = sorted(service_areas) if service_areas else []

    except FileNotFoundError:
        print(f"Ошибка: Файл '{filename}' не найден.")
    except KeyError:
        print(f"Ошибка: Лист '{sheet_name}' не найден")
    except Exception as e:
        print(f"Произошла ошибка: {e}")

    return table_of_patients, report_date, sorted_service_areas, holiday_dates#таблица, дата отчета, участки, даты выходных


filename = "Патронаж.xlsx"
sheet_name = "Лист1"
report_date = "C1"
data_of_patients = read_excel_and_filling_in_data(filename, sheet_name, report_date)
output_file = creating_a_excel_table_of_patients(data_of_patients)
format_table_for_print(output_file)