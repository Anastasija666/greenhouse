"""Графический интерфейс
Автор всего файла: Суслова А.А."""
import os
import sys
import numpy as np
import pandas as pd
import tkinter as tki
import tkinter.ttk as ttk
from tkinter import font
s = os.path.abspath("..")
os.chdir(s)
sys.path.append("library")
from input_database import input_database
import text_reports as t
import visual_reports as v

def clck():
    """
    Обработка нажатия кнопки для редактирования датабазы
    Автор: Суслова А.А.
    """
    for widgets in root.winfo_children():
        widgets.destroy()
    # Создание фрейма для кнопок и выбора файла
    control_frame = ttk.Frame(root)
    control_frame.pack(padx=10, pady=10)
    # Создание фрейма для отображения базы данных
    database_frame = ttk.Frame(root)
    database_frame.pack(padx=10, pady=10)

    # Получение списка файлов .pckl из папки "data"
    data_dir = os.path.join(s, "data")
    file_paths = [os.path.join(data_dir, f) for f in os.listdir(data_dir)
                  if f.endswith(".pckl")]

    # Создание выпадающего списка с файлами
    selected_file = tki.StringVar()
    file_list = ttk.Combobox(control_frame, font=font1,
                             textvariable=selected_file,
                             values=file_paths, state="readonly")
    file_list.grid(row=0, column=0, padx=10, pady=10)

    def open_file():
        """
        Функция для открытия выбранного файла
        Автор: Суслова А.А.
        """
        def display_data():
            """
            Функция для вывода файлов .pckl нв экран
            Автор: Суслова А.А.
            """
            # Очистка фрейма с базой данных
            for widget in database_frame.winfo_children():
                widget.destroy()

            file_path = selected_file.get()
            database = pd.read_pickle(file_path)
            height, width = database.shape
            # Создание виджетов Entry для редактирования данных
            entry_widgets = []
            # Создание вертикального Scrollbar
            v_scrollbar = ttk.Scrollbar(database_frame, orient="vertical")
            v_scrollbar.grid(row=0, column=width, sticky="ns")
            # Создание горизонтального Scrollbar
            h_scrollbar = ttk.Scrollbar(database_frame, orient="horizontal")
            h_scrollbar.grid(row=height, column=0, sticky="ew")

            # Создание таблицы с Scrollbar
            data_canvas = tki.Canvas(database_frame, width=650, height=250,
                                     scrollregion=(0, 0, width*200, height*50))
            data_canvas.grid(row=0, column=0, sticky="nsew")
            data_canvas.configure(yscrollcommand=v_scrollbar.set,
                                  xscrollcommand=h_scrollbar.set)
            v_scrollbar.config(command=data_canvas.yview)
            h_scrollbar.config(command=data_canvas.xview)

            data_frame = ttk.Frame(data_canvas)
            data_canvas.create_window((width, height), window=data_frame,
                                      anchor="nw")

            # Вывод названий столбцов
            for j in range(width):
                label = ttk.Label(data_frame, text=database.columns.values[j],
                                  font=font1, width=15)
                label.grid(row=0, column=j)

            # Создание матрицы из entry и запотнение ее значениями
            for i in range(height):
                row = []
                for j in range(width):
                    entry_widget = ttk.Entry(data_frame, font=font1, width=15)
                    entry_widget.grid(row=i+1, column=j)
                    entry_widget.insert(0, str(database.iloc[i, j]))
                    row.append(entry_widget)
                entry_widgets.append(row)

            def save_changes():
                """
                Функция для сохранения изменений
                Автор: Суслова А.А.
                """
                # Получение значений из виджетов Entry и обновление базы данных
                for i, row in enumerate(entry_widgets):
                    for j, entry in enumerate(row):
                        database.iloc[i, j] = entry.get()
                file_path = selected_file.get()
                # Сохранение обновленной базы данных в файл
                database.to_pickle(file_path)

            def save_as():
                """
                Функция для сохранения датабазы в новый файл
                Автор: Суслова А.А.
                """
                # Получение значений из виджетов Entry и обновление базы данных
                from tkinter import filedialog as fld
                for i, row in enumerate(entry_widgets):
                    for j, entry in enumerate(row):
                        database.iloc[i, j] = entry.get()

                ftypes = [('Excel файлы', '*.xlsx'), ('Pickle файлы', '*.pckl'),
                          ('Все файлы', '*')]
                dlg = fld.SaveAs(filetypes = ftypes)
                file_path = dlg.show()
                # Сохранение обновленной базы данных в файл
                if file_path.endswith('.pckl'):
                    database.to_pickle(file_path)
                elif file_path.endswith('.xlsx'):
                    database.to_excel(file_path, index=False)
                else:
                    # Если расширение файла не соответствует поддерживаемым, добавляем .pckl
                    if not file_path.endswith(('.pckl', '.xlsx')):
                        file_path += '.pckl'
                    database.to_pickle(file_path)

            def delete():
                """
                Функция для удаления базы данных и связанных с ней кнопок с экрана
                Автор: Суслова А.А.
                """
                for widget in database_frame.winfo_children():
                    widget.destroy()
                btn_add.destroy()
                btn_del.destroy()
                btn_delr.destroy()
                btn_save.destroy()
                btn_save2.destroy()

            btn_save = ttk.Button(control_frame, text="Сохранить",
                                  command=save_changes)
            btn_save2 = ttk.Button(control_frame, text="Сохранить как",
                                   command=save_as)
            btn_del = ttk.Button(control_frame, text="Очистить поле",
                                 command=delete)
            btn_del.grid(row=2, column=1, padx=8, pady=8)
            btn_save.grid(row=0, column=2, padx=8, pady=8)
            btn_save2.grid(row=1, column=2, padx=8, pady=8)

        def add_row():
            """
            Функция для добавления пустой строки после выбранной
            Автор: Суслова А.А.
            """
            window = tki.Toplevel()
            window.title("Добавление строки")
            window.geometry("550x150")

            def add_r():
                """
                Функция для добавления пустой строки в датабазу и 
                обновления таблицы на экране
                Автор: Суслова А.А.
                """
                selected_row = spinbox.get()
                window.destroy()
                for widget in database_frame.winfo_children():
                    widget.destroy()

                file_path = selected_file.get()
                database = pd.read_pickle(file_path)
                database = pd.concat([database.iloc[:int(selected_row)], \
                pd.DataFrame({k: [''] for k in database.columns}), \
                database.iloc[int(selected_row):]]).reset_index(drop=True)
                database.to_pickle(file_path)
                display_data()

            file_path = selected_file.get()
            database = pd.read_pickle(file_path)
            height = database.shape[0]
            L1 = tki.Label(window, font=font1, text="Выберите строку после которой нужно добавить:")
            L1.pack(anchor="nw", padx=8, pady=8)
            spinbox = ttk.Spinbox(window, from_=0, to=height, wrap=True)
            spinbox.pack(anchor="nw", padx=8, pady=8)
            btn = ttk.Button(window, text='Выбрать', command=add_r)
            btn.pack(anchor="s", padx=10, pady=10)

        def delete_row():
            """
            Функция для удаления строки по номеру
            Автор: Суслова А.А.
            """
            window = tki.Toplevel()
            window.title("Удаление строки")
            window.geometry("350x150")

            def del_r():
                """
                Функция для удаления строки из датабазы и обновления
                таблицы на экране
                Автор: Суслова А.А."""
                selected_row = spinbox.get()
                window.destroy()
                for widget in database_frame.winfo_children():
                    widget.destroy()

                file_path = selected_file.get()
                database = pd.read_pickle(file_path)
                database = database.drop(database.index[int(selected_row)-1])
                database.to_pickle(file_path)
                display_data()

            file_path = selected_file.get()
            database = pd.read_pickle(file_path)
            height = database.shape[0]
            L1 = tki.Label(window, font=font1, text="Выберите номер удаляемой строки:")
            L1.pack(anchor="nw", padx=8, pady=8)
            spinbox = ttk.Spinbox(window, from_=1, to=height, wrap=True)
            spinbox.pack(anchor="nw", padx=8, pady=8)
            btn = ttk.Button(window, text='Выбрать', command=del_r)
            btn.pack(anchor="s", padx=10, pady=10)

        display_data()

        btn_delr = ttk.Button(control_frame, text="Удалить строку", command=delete_row)
        btn_add = ttk.Button(control_frame, text="Добавить строку", command=add_row)
        btn_add.grid(row=0, column=1, padx=8, pady=8)
        btn_delr.grid(row=1, column=1, padx=8, pady=8)

    btn_open = ttk.Button(control_frame, text="Открыть", command=open_file)
    btn_open.grid(row=1, column=0, padx=10, pady=10)

    btn = ttk.Button(control_frame, text='На главную', command=clck3)
    btn.grid(row=2, column=2, padx=10, pady=10)

def clck1():
    """
    Обработка нажатия кнопки для создания отчета
    Автор: Суслова А.А.
    """
    for widgets in root.winfo_children():
        widgets.destroy()

    # Создание фрейма для кнопок и выбора файла
    control = ttk.Frame(root)
    control.pack(padx=10, pady=10)

    def graf():
        """
        В данной функции происходит создание графических отчетов
        Автор: Суслова А.А.
        """
        # Создание выпадающего списка с файлами
        grafs = ["Должности в отсеке", "Зарплата сотрудников", "Количество цветов",
                 "Прибыль поставщика"]        
        selected_file_g = tki.StringVar()
        file_list = ttk.Combobox(control, font=font1, textvariable=selected_file_g,
                                 values=grafs, width=15, state="readonly")
        file_list.grid(row=0, column=2, padx=10, pady=10)

        def show_graf():
            """
            В данной функции происходит просмотр выбранного графического отчета
            Автор: Суслова А.А.
            """
            match selected_file_g.get():
                case "Должности в отсеке":
                    v.section_post()
                case "Зарплата сотрудников":
                    v.plot_salaries()
                case "Количество цветов":
                    v.plot_flower_histogram()
                case "Прибыль поставщика":
                    v.supplier_profit()

        def save_as2():
            """
            В данной функции происходит сохранение просмотренных графических 
            отчетов совмещенное с контрольным просмотром 
            Автор: Суслова А.А.
            """
            match selected_file_g.get():
                case "Должности в отсеке":
                    v.section_post(save=True)
                case "Зарплата сотрудников":
                    v.plot_salaries(save=True)
                case "Количество цветов":
                    v.plot_flower_histogram(save=True)
                case "Прибыль поставщика":
                    v.supplier_profit(save=True)

        btn_s2 = ttk.Button(control, text='Сохранить как', command=save_as2)
        btn_s2.grid(row=0, column=3, padx=10, pady=10)
        btnch = ttk.Button(control, text='Показать', command=show_graf)
        btnch.grid(row=1, column=2, padx=10, pady=10)

    def text():
        """
        В данной функции происходит создание текстовых отчетов
        Автор: Суслова А.А.
        """
        # Создание фрейма для отображения текстовых отчетов
        database_frame = ttk.Frame(root)
        database_frame.pack(padx=10, pady=10)

        # Создание выпадающего списка с файлами
        grafs = ["Количество сотрудников", "Зарплата сотрудников", \
                 "Выручка с продаж", "Стоимость поставок", "Растения"]        
        selected_file_t = tki.StringVar()
        file_list = ttk.Combobox(control,
                                 font=font1,
                                 textvariable=selected_file_t,
                                 values=grafs,
                                 width=15,
                                 state="readonly")
        file_list.grid(row=0, column=2, padx=10, pady=10)

        def show_text():
            """
            В данной функции происходит просмотр текстовых отчетов
            Автор: Суслова А.А.
            """
            match selected_file_t.get():
                case "Количество сотрудников":
                    window = tki.Toplevel()
                    window.title("Выбор значений для отчета")
                    window.geometry("700x300")

                    L_1 = tki.Label(window, font=font1, text="Выберите желаемый отчет:")
                    L_1.pack(anchor="nw")

                    var = ["подсчет всех нанятых сотрудников", \
                    "подсчет сотрудников со статусом «работает»", \
                    "подсчет сотрудников, ожидающих зарплату"]
                    var_s = tki.StringVar(value=var[0])
                    rad1 = tki.Radiobutton(window, text=var[0], value=var[0],
                                           font=font1, variable=var_s)
                    rad2 = tki.Radiobutton(window, text=var[1], value=var[1],
                                           font=font1, variable=var_s)
                    rad3 = tki.Radiobutton(window, text=var[2], value=var[2],
                                           font=font1, variable=var_s)
                    rad1.pack(anchor="n")
                    rad2.pack(anchor="n")
                    rad3.pack(anchor="n")

                    L_3 = tki.Label(window, font=font1, text="Выберите желаемую часть отчета:")
                    L_3.pack(anchor="nw")

                    var3 = ["полная", "краткая",]
                    var_s4 = tki.StringVar(value=var3[0])
                    rad13 = tki.Radiobutton(window,
                                           text=var3[0],
                                           value=var3[0],
                                           font=font1,
                                           variable=var_s4)
                    rad23 = tki.Radiobutton(window,
                                           text=var3[1],
                                           value=var3[1],
                                           font=font1,
                                           variable=var_s4)
                    rad13.pack(anchor="n")
                    rad23.pack(anchor="n")

                    def sh_1():
                        """Функция для вывода на экран текстового отчета
                        Автор: Суслова А.А."""
                        window.destroy()
                        match var_s.get():
                            case "подсчет всех нанятых сотрудников":
                                mode = "стандартный"
                            case "подсчет сотрудников со статусом «работает»":
                                mode = "рабочий"
                            case "подсчет сотрудников, ожидающих зарплату":
                                mode = "платёжный"
                        match var_s4.get():
                            case "полная":
                                n = 0
                            case "краткая":
                                n = 1
                        database = t.employee_count(mode)[n]
                        height, width = database.shape

                        # Создание виджетов Entry для редактирования данных
                        entry_widgets = []
                        # Создание вертикального Scrollbar
                        v_scrollbar = ttk.Scrollbar(database_frame, orient="vertical")
                        v_scrollbar.grid(row=0, column=width, sticky="ns")
                        # Создание горизонтального Scrollbar
                        h_scrollbar = ttk.Scrollbar(database_frame, orient="horizontal")
                        h_scrollbar.grid(row=height, column=0, sticky="ew")

                        # Создание таблицы с Scrollbar
                        data_canvas = tki.Canvas(database_frame,
                                                 width=650,
                                                 height=250,
                                                 scrollregion=(0, 0,
                                                               width*200,
                                                               height*50))
                        data_canvas.grid(row=0, column=0, sticky="nsew")
                        data_canvas.configure(yscrollcommand=v_scrollbar.set,
                                              xscrollcommand=h_scrollbar.set)
                        v_scrollbar.config(command=data_canvas.yview)
                        h_scrollbar.config(command=data_canvas.xview)

                        data_frame = ttk.Frame(data_canvas)
                        data_canvas.create_window((width, height),
                                                  window=data_frame, anchor="nw")

                        # Вывод названий столбцов
                        for j in range(width):
                            label = ttk.Label(data_frame, text=database.columns.values[j],
                                              font=font1, width=15)
                            label.grid(row=0, column=j+1)

                        rows = database.index.tolist()
                        for j in range(height):
                            label = ttk.Label(data_frame,
                                              text=str(rows[j]),
                                              font=font1,
                                              width=7)
                            label.grid(row=j+1, column=0)

                        for i in range(height):
                            row = []
                            for j in range(width):
                                entry_widget = ttk.Entry(data_frame,
                                                         font=font1,
                                                         width=15)
                                entry_widget.grid(row=i+1, column=j+1)
                                entry_widget.insert(0, str(database.iloc[i, j]))
                                row.append(entry_widget)
                            entry_widgets.append(row)

                        def save_t1():
                            """"""
                            from tkinter import filedialog as fld
                            ftypes = [('Excel файлы', '*.xlsx')]
                            dlg = fld.SaveAs(filetypes = ftypes)
                            file_path = dlg.show()+'.xlsx'
                            t.employee_count(mode, save = True, name=file_path)

                        btn_s = ttk.Button(control,
                                           text='Сохранить как',
                                           command=save_t1)
                        btn_s.grid(row=0, column=3, padx=10, pady=10)
                        
                        def del_frame1():
                            """
                            Данная функция убирает с экрана таблицу отчета и кнопку для 
                            удаления с экрана отчета
                            Автор: Суслова А.А.
                            """
                            data_canvas.destroy()
                            v_scrollbar.destroy()
                            h_scrollbar.destroy()
                            btnsh.destroy()

                        btnsh = ttk.Button(control, text='Очистить', command=del_frame1)
                        btnsh.grid(row=1, column=0, padx=10, pady=10)

                    btn = ttk.Button(window, text='Выбрать', command=sh_1)
                    btn.pack(anchor="s", padx=10, pady=10)

                case "Зарплата сотрудников":
                    window = tki.Toplevel()
                    window.title("Выбор значений для отчета")
                    window.geometry("700x300")

                    L_1 = tki.Label(window, font=font1, text="Выберите желаемый отчет:")
                    L_1.pack(anchor="nw")

                    var = ["подсчет зарплаты всех сотрудников, которым она положена", \
                    "подсчет стоимости оплачиваемого отпуска сотрудников"]
                    var_s = tki.StringVar(value=var[0])
                    rad1 = tki.Radiobutton(window,
                                           text=var[0],
                                           value=var[0],
                                           font=font1,
                                           variable=var_s)
                    rad2 = tki.Radiobutton(window,
                                           text=var[1],
                                           value=var[1],
                                           font=font1,
                                           variable=var_s)
                    rad1.pack(anchor="n")
                    rad2.pack(anchor="n")

                    L_3 = tki.Label(window, font=font1, text="Выберите желаемую часть отчета:")
                    L_3.pack(anchor="nw")

                    var3 = ["полная", "краткая",]
                    var_s4 = tki.StringVar(value=var3[0])
                    rad13 = tki.Radiobutton(window,
                                           text=var3[0],
                                           value=var3[0],
                                           font=font1,
                                           variable=var_s4)
                    rad23 = tki.Radiobutton(window,
                                           text=var3[1],
                                           value=var3[1],
                                           font=font1,
                                           variable=var_s4)
                    rad13.pack(anchor="n")
                    rad23.pack(anchor="n")

                    def sh_2():
                        """
                        Функция для создания отчета о зарплате сотрудников
                        """
                        window.destroy()
                        match var_s.get():
                            case "подсчет зарплаты всех сотрудников, которым она положена":
                                mode = "стандартный"
                            case "подсчет стоимости оплачиваемого отпуска сотрудников":
                                mode = "отпускные"
                        match var_s4.get():
                            case "полная":
                                n = 0
                            case "краткая":
                                n = 1
                        database = t.salary_report(mode)[n]
                        height, width = database.shape

                        # Создание виджетов Entry для редактирования данных
                        entry_widgets = []
                        # Создание вертикального Scrollbar
                        v_scrollbar = ttk.Scrollbar(database_frame,
                                                    orient="vertical")
                        v_scrollbar.grid(row=0, column=width, sticky="ns")
                        # Создание горизонтального Scrollbar
                        h_scrollbar = ttk.Scrollbar(database_frame,
                                                    orient="horizontal")
                        h_scrollbar.grid(row=height, column=0, sticky="ew")

                        # Создание таблицы с Scrollbar
                        data_canvas = tki.Canvas(database_frame,
                                                 width=650, height=250,
                                                 scrollregion=(0, 0, width*200,
                                                               height*50))
                        data_canvas.grid(row=0, column=0, sticky="nsew")
                        data_canvas.configure(yscrollcommand=v_scrollbar.set,
                                              xscrollcommand=h_scrollbar.set)
                        v_scrollbar.config(command=data_canvas.yview)
                        h_scrollbar.config(command=data_canvas.xview)

                        data_frame = ttk.Frame(data_canvas)
                        data_canvas.create_window((width, height),
                                                  window=data_frame,
                                                  anchor="nw")

                        # Вывод названий столбцов
                        for j in range(width):
                            label = ttk.Label(data_frame, text=database.columns.values[j],
                                              font=font1, width=15)
                            label.grid(row=0, column=j+1)

                        rows = database.index.tolist()
                        for j in range(height):
                            label = ttk.Label(data_frame,
                                              text=str(rows[j]),
                                              font=font1, width=7)
                            label.grid(row=j+1, column=0)

                        for i in range(height):
                            row = []
                            for j in range(width):
                                entry_widget = ttk.Entry(data_frame,
                                                         font=font1,
                                                         width=15)
                                entry_widget.grid(row=i+1, column=j+1)
                                entry_widget.insert(0, str(database.iloc[i, j]))
                                row.append(entry_widget)
                            entry_widgets.append(row)

                        def save_t2():
                            """
                            Функция для сохранения отчета о зарплате работников
                            """
                            from tkinter import filedialog as fld
                            ftypes = [('Excel файлы', '*.xlsx')]
                            dlg = fld.SaveAs(filetypes = ftypes)
                            file_path = dlg.show()+'.xlsx'
                            t.salary_report(mode, save = True, name=file_path)

                        btn_s = ttk.Button(control,
                                           text='Сохранить как',
                                           command=save_t2)
                        btn_s.grid(row=0, column=3, padx=10, pady=10)

                        def del_frame2():
                            """
                            Данная функция убирает с экрана таблицу отчета и кнопку для 
                            удаления с экрана отчета
                            Автор: Суслова А.А.
                            """
                            data_canvas.destroy()
                            v_scrollbar.destroy()
                            h_scrollbar.destroy()
                            btnsh2.destroy()

                        btnsh2 = ttk.Button(control, text='Очистить', command=del_frame2)
                        btnsh2.grid(row=1, column=0, padx=10, pady=10)

                    btn = ttk.Button(window, text='Выбрать', command=sh_2)
                    btn.pack(anchor="s", padx=10, pady=10)

                case "Стоимость поставок":
                    database = t.company_supply_cost_report()
                    height, width = database.shape

                    # Создание виджетов Entry для редактирования данных
                    entry_widgets = []
                    # Создание вертикального Scrollbar
                    v_scrollbar = ttk.Scrollbar(database_frame,
                                                orient="vertical")
                    v_scrollbar.grid(row=0, column=width, sticky="ns")
                    # Создание горизонтального Scrollbar
                    h_scrollbar = ttk.Scrollbar(database_frame,
                                                orient="horizontal")
                    h_scrollbar.grid(row=height, column=0, sticky="ew")

                    # Создание таблицы с Scrollbar
                    data_canvas = tki.Canvas(database_frame,
                                             width=650, height=250,
                                             scrollregion=(0, 0, width*200, height*50))
                    data_canvas.grid(row=0, column=0, sticky="nsew")
                    data_canvas.configure(yscrollcommand=v_scrollbar.set,
                                          xscrollcommand=h_scrollbar.set)
                    v_scrollbar.config(command=data_canvas.yview)
                    h_scrollbar.config(command=data_canvas.xview)

                    data_frame = ttk.Frame(data_canvas)
                    data_canvas.create_window((width, height),
                                              window=data_frame,
                                              anchor="nw")

                    # Вывод названий столбцов
                    for j in range(width):
                        label = ttk.Label(data_frame, text=database.columns.values[j],
                                          font=font1, width=15)
                        label.grid(row=0, column=j+1)

                    rows = database.index.tolist()
                    for j in range(height):
                        label = ttk.Label(data_frame,
                                          text=str(rows[j]),
                                          font=font1, width=15)
                        label.grid(row=j+1, column=0)

                    for i in range(height):
                        row = []
                        for j in range(width):
                            entry_widget = ttk.Entry(data_frame,
                                                     font=font1,
                                                     width=15)
                            entry_widget.grid(row=i+1, column=j+1)
                            entry_widget.insert(0, str(database.iloc[i, j]))
                            row.append(entry_widget)
                        entry_widgets.append(row)

                    def save_t4():
                        """"""
                        from tkinter import filedialog as fld
                        ftypes = [('Excel файлы', '*.xlsx')]
                        dlg = fld.SaveAs(filetypes = ftypes)
                        file_path = dlg.show()+'.xlsx'
                        t.company_supply_cost_report(save = True, name=file_path)

                    btn_s = ttk.Button(control,
                                       text='Сохранить как',
                                       command=save_t4)
                    btn_s.grid(row=0, column=3, padx=10, pady=10)

                    def del_frame3():
                        """
                        Данная функция убирает с экрана таблицу отчета и кнопку для 
                        удаления с экрана отчета
                        Автор: Суслова А.А.
                        """
                        data_canvas.destroy()
                        v_scrollbar.destroy()
                        h_scrollbar.destroy()
                        btnsh3.destroy()

                    btnsh3 = ttk.Button(control, text='Очистить', command=del_frame3)
                    btnsh3.grid(row=1, column=0, padx=10, pady=10)

                case "Выручка с продаж":
                    window = tki.Toplevel()
                    window.title("Выбор значений для отчета")
                    window.geometry("700x500")

                    L_1 = tki.Label(window, font=font1, text="Выберите желаемый отчет:")
                    L_1.pack(anchor="nw")

                    var = ["подсчет выручки со всех растений", \
                    "подсчет выручки с растений определённого вида", \
                    "подсчет и показ выручки, удовлетворяющей определённому условию"]
                    var_s6 = tki.StringVar(value=var[0])
                    rad1 = tki.Radiobutton(window,
                                           text=var[0],
                                           value=var[0],
                                           font=font1,
                                           variable=var_s6)
                    rad2 = tki.Radiobutton(window,
                                           text=var[1],
                                           value=var[1],
                                           font=font1,
                                           variable=var_s6)
                    rad3 = tki.Radiobutton(window,
                                           text=var[2],
                                           value=var[2],
                                           font=font1,
                                           variable=var_s6)
                    rad1.pack(anchor="n")
                    rad2.pack(anchor="n")
                    rad3.pack(anchor="n")

                    L_2 = tki.Label(window, font=font1, text="Выберите режим отчета:")
                    L_2.pack(anchor="w")

                    var2 = ["подсчет и показ выручки 101 отсека", \
                    "подсчет и показ выручки 102 отсека", \
                    "подсчет и показ выручки 103 отсека",
                    "подсчет выручки со всех отсеков"]
                    var_s22 = tki.StringVar(value=var2[3])
                    rad11 = tki.Radiobutton(window,
                                           text=var2[0],
                                           value=var2[0],
                                           font=font1,
                                           variable=var_s22)
                    rad21 = tki.Radiobutton(window,
                                           text=var2[1],
                                           value=var2[1],
                                           font=font1,
                                           variable=var_s22)
                    rad31 = tki.Radiobutton(window,
                                           text=var2[2],
                                           value=var2[2],
                                           font=font1,
                                           variable=var_s22)
                    rad41 = tki.Radiobutton(window,
                                           text=var2[3],
                                           value=var2[3],
                                           font=font1,
                                           variable=var_s22)
                    rad11.pack(anchor="n")
                    rad21.pack(anchor="n")
                    rad31.pack(anchor="n")
                    rad41.pack(anchor="n")

                    L_3 = tki.Label(window, font=font1,
                                    text="Выберите желаемую часть отчета:")
                    L_3.pack(anchor="nw")

                    var3 = ["полная", "краткая",]
                    var_s3 = tki.StringVar(value=var3[0])
                    rad13 = tki.Radiobutton(window,
                                           text=var3[0],
                                           value=var3[0],
                                           font=font1,
                                           variable=var_s3)
                    rad23 = tki.Radiobutton(window,
                                           text=var3[1],
                                           value=var3[1],
                                           font=font1,
                                           variable=var_s3)
                    rad13.pack(anchor="n")
                    rad23.pack(anchor="n")

                    def sh_4():
                        """
                        Функция для создания отчета о зарплате сотрудников
                        """
                        window.destroy()
                        match var_s22.get():
                            case "подсчет и показ выручки 101 отсека":
                                section = "101"
                            case "подсчет и показ выручки 102 отсека":
                                section = "102"
                            case "подсчет и показ выручки 103 отсека":
                                section = "103"
                            case "подсчет выручки со всех отсеков":
                                section = "все"

                        match var_s3.get():
                            case "полная":
                                n = 0
                            case "краткая":
                                n = 1

                        match var_s6.get():
                            case "подсчет выручки со всех растений":
                                mode = "стандартный"
                            case "подсчет выручки с растений определённого вида":
                               window_2 = tki.Toplevel()
                               window_2.title("Выбор значений для отчета")
                               window_2.geometry("300x100")

                               L_4 = tki.Label(window_2, font=font1,
                                               text="Выберите вид растения:")
                               L_4.pack(anchor="w")

                               var5 = ["Мелисса", "Сирень", "Орхидея", "Гладиолус"]
                               var_s5 = tki.StringVar(value=var5[0])
                               combo = ttk.Combobox(window_2, textvariable=var_s5, font=font1, values=var5, state="readonly")
                               combo.pack(anchor="n")
                               # Получаем выбранное значение после закрытия окна
                               window_2.wait_window(window_2)
                               mode = var_s5.get()

                               # Закрываем окно
                               window_2.destroy()

                            case "подсчет и показ выручки, удовлетворяющей определённому условию":
                                window2 = tki.Toplevel()
                                window2.title("Выбор значений для отчета")
                                window2.geometry("400x150")

                                L_4 = tki.Label(window2, font=font1,
                                                text="Выберите знак и число сортировки:")
                                L_4.pack(anchor="w")

                                var5 = [">", "<", "=", "<=", ">="]
                                var_s5 = tki.StringVar(value=var5[0])
                                combo = ttk.Combobox(window2, textvariable=var_s5,
                                                     font=font1, values=var5)
                                combo.pack(anchor="w")

                                spin = ttk.Spinbox(window2, from_=0, to=1000)
                                spin.pack(anchor="n", padx=8, pady=8)

                                # Получаем выбранное значение после закрытия окна
                                window2.wait_window(window2)
                                mode = "ВЫРУЧКА " + var_s5.get() + spin.get()

                                window2.destroy()

                        database = t.plant_selling_revenue_report(mode, section)[n]
                        height, width = database.shape

                        # Создание виджетов Entry для редактирования данных
                        entry_widgets = []
                        # Создание вертикального Scrollbar
                        v_scrollbar = ttk.Scrollbar(database_frame,
                                                    orient="vertical")
                        v_scrollbar.grid(row=0, column=width, sticky="ns")
                        # Создание горизонтального Scrollbar
                        h_scrollbar = ttk.Scrollbar(database_frame,
                                                    orient="horizontal")
                        h_scrollbar.grid(row=height, column=0, sticky="ew")

                        # Создание таблицы с Scrollbar
                        data_canvas = tki.Canvas(database_frame,
                                                 width=650, height=250,
                                                 scrollregion=(0, 0, width*200,
                                                               height*50))
                        data_canvas.grid(row=0, column=0, sticky="nsew")
                        data_canvas.configure(yscrollcommand=v_scrollbar.set,
                                              xscrollcommand=h_scrollbar.set)
                        v_scrollbar.config(command=data_canvas.yview)
                        h_scrollbar.config(command=data_canvas.xview)

                        data_frame = ttk.Frame(data_canvas)
                        data_canvas.create_window((width, height),
                                                  window=data_frame,
                                                  anchor="nw")

                        # Вывод названий столбцов
                        for j in range(width):
                            label = ttk.Label(data_frame,
                                              text=database.columns.values[j],
                                              font=font1, width=15)
                            label.grid(row=0, column=j+1)
                        #Вывод названий строк
                        rows = database.index.tolist()
                        for j in range(height):
                            label = ttk.Label(data_frame,
                                              text=str(rows[j]),
                                              font=font1, width=5)
                            label.grid(row=j+1, column=0)
                        for i in range(height):
                            row = []
                            for j in range(width):
                                entry_widget = ttk.Entry(data_frame,
                                                         font=font1,
                                                         width=15)
                                entry_widget.grid(row=i+1, column=j+1)
                                entry_widget.insert(0, str(database.iloc[i, j]))
                                row.append(entry_widget)
                            entry_widgets.append(row)

                        def save_t4():
                            """
                            Функция для сохранения отчета о зарплате работников
                            """
                            from tkinter import filedialog as fld
                            ftypes = [('Excel файлы', '*.xlsx')]
                            dlg = fld.SaveAs(filetypes = ftypes)
                            file_path = dlg.show()+'.xlsx'
                            t.plant_selling_revenue_report(mode,
                                                           section,
                                                           save = True,
                                                           name=file_path)

                        btn_s = ttk.Button(control, text='Сохранить как',
                                           command=save_t4)
                        btn_s.grid(row=0, column=3, padx=10, pady=10)

                        def del_frame4():
                            """
                            Данная функция убирает с экрана таблицу отчета и кнопку для 
                            удаления с экрана отчета
                            Автор: Суслова А.А.
                            """
                            data_canvas.destroy()
                            v_scrollbar.destroy()
                            h_scrollbar.destroy()
                            btnsh4.destroy()

                        btnsh4 = ttk.Button(control, text='Очистить', command=del_frame4)
                        btnsh4.grid(row=1, column=0, padx=10, pady=10)

                    btn = ttk.Button(window, text='Выбрать', command=sh_4)
                    btn.pack(anchor="s", padx=10, pady=10)

                case "Растения":
                    window = tki.Toplevel()
                    window.title("Выбор значений для отчета")
                    window.geometry("700x500")
                    L_1 = tki.Label(window, font=font1,
                                    text="Выберите желаемый отчет:")
                    L_1.pack(anchor="nw")
                    var = ["подсчет выручки со всех растений", \
                    "подсчет статистики по качественным переменным", \
                    "подсчет статистики по количественным переменным"]
                    var_s = tki.StringVar(value=var[0])
                    rad1 = tki.Radiobutton(window,
                                           text=var[0],
                                           value=var[0],
                                           font=font1,
                                           variable=var_s)
                    rad2 = tki.Radiobutton(window,
                                           text=var[1],
                                           value=var[1],
                                           font=font1,
                                           variable=var_s)
                    rad3 = tki.Radiobutton(window,
                                           text=var[2],
                                           value=var[2],
                                           font=font1,
                                           variable=var_s)
                    rad1.pack(anchor="n")
                    rad2.pack(anchor="n")
                    rad3.pack(anchor="n")

                    L_2 = tki.Label(window, font=font1,
                                    text="Выберите режим отчета:")
                    L_2.pack(anchor="w")

                    var2 = ["подсчет и показ статистики 101 отсека", \
                    "подсчет и показ статистики 102 отсека", \
                    "подсчет и показ статистики 103 отсека",
                    "подсчет и показ статистики всех отсеков"]
                    var_s2 = tki.StringVar(value=var2[3])
                    rad11 = tki.Radiobutton(window,
                                           text=var2[0],
                                           value=var2[0],
                                           font=font1,
                                           variable=var_s2)
                    rad21 = tki.Radiobutton(window,
                                           text=var2[1],
                                           value=var2[1],
                                           font=font1,
                                           variable=var_s2)
                    rad31 = tki.Radiobutton(window,
                                           text=var2[2],
                                           value=var2[2],
                                           font=font1,
                                           variable=var_s2)
                    rad41 = tki.Radiobutton(window,
                                           text=var2[3],
                                           value=var2[3],
                                           font=font1,
                                           variable=var_s2)
                    rad11.pack(anchor="n")
                    rad21.pack(anchor="n")
                    rad31.pack(anchor="n")
                    rad41.pack(anchor="n")

                    L_3 = tki.Label(window, font=font1,
                                    text="Выберите желаемую часть отчета:")
                    L_3.pack(anchor="nw")
                    var3 = ["первая", "вторая",]
                    var_s3 = tki.StringVar(value=var3[0])
                    rad13 = tki.Radiobutton(window,
                                           text=var3[0],
                                           value=var3[0],
                                           font=font1,
                                           variable=var_s3)
                    rad23 = tki.Radiobutton(window,
                                           text=var3[1],
                                           value=var3[1],
                                           font=font1,
                                           variable=var_s3)
                    rad13.pack(anchor="n")
                    rad23.pack(anchor="n")

                    def sh_3():
                        """
                        Функция для создания отчета о зарплате сотрудников
                        """
                        window.destroy()
                        match var_s.get():
                            case "подсчет выручки со всех растений":
                                mode = "стандартный"
                            case "подсчет статистики по качественным переменным":
                                mode = "частотность цветов"
                            case "подсчет статистики по количественным переменным":
                                mode = "статистика цен"

                        match var_s2.get():
                            case "подсчет и показ статистики 101 отсека":
                                section = "101"
                            case "подсчет и показ статистики 102 отсека":
                                section = "102"
                            case "подсчет и показ статистики 103 отсека":
                                section = "103"
                            case "подсчет и показ статистики всех отсеков":
                                section = "все"

                        match var_s3.get():
                            case "первая":
                                n = 0
                            case "вторая":
                                n = 1
                        database = t.plant_statistics(mode, section)[n]
                        height, width = database.shape
                        if database.empty:
                            lb = tki.Label(database_frame, font=font1, 
                                           text = "Отчет с такими данными сделать невозможно")
                            lb.pack(anchor="nw")
                        else:
                            # Создание виджетов Entry для редактирования данных
                            entry_widgets = []
                            # Создание вертикального Scrollbar
                            v_scrollbar = ttk.Scrollbar(database_frame,
                                                        orient="vertical")
                            v_scrollbar.grid(row=0, column=width, sticky="ns")
                            # Создание горизонтального Scrollbar
                            h_scrollbar = ttk.Scrollbar(database_frame,
                                                        orient="horizontal")
                            h_scrollbar.grid(row=height, column=0, sticky="ew")

                            # Создание таблицы с Scrollbar
                            data_canvas = tki.Canvas(database_frame,
                                                     width=650, height=250,
                                                     scrollregion=(0, 0, width*200,
                                                                   height*50))
                            data_canvas.grid(row=0, column=0, sticky="nsew")
                            data_canvas.configure(yscrollcommand=v_scrollbar.set,
                                                  xscrollcommand=h_scrollbar.set)
                            v_scrollbar.config(command=data_canvas.yview)
                            h_scrollbar.config(command=data_canvas.xview)

                            data_frame = ttk.Frame(data_canvas)
                            data_canvas.create_window((width, height),
                                                      window=data_frame,
                                                      anchor="nw")

                            # Вывод названий столбцов
                            for j in range(width):
                                label = ttk.Label(data_frame,
                                                  text=database.columns.values[j],
                                                  font=font1, width=8)
                                label.grid(row=0, column=j+1)

                            #Вывод названий строк
                            rows = database.index.tolist()
                            for j in range(height):
                                label = ttk.Label(data_frame,
                                                  text=str(rows[j]),
                                                  font=font1, width=25)
                                label.grid(row=j+1, column=0)
                            #Вывод таблицы отчета
                            for i in range(height):
                                row = []
                                for j in range(width):
                                    entry_widget = ttk.Entry(data_frame,
                                                             font=font1,
                                                             width=8)
                                    entry_widget.grid(row=i+1, column=j+1)
                                    entry_widget.insert(0, str(database.iloc[i, j]))
                                    row.append(entry_widget)
                                entry_widgets.append(row)
                            def save_t3():
                                """
                                Функция для сохранения отчета о зарплате работников
                                """
                                from tkinter import filedialog as fld
                                ftypes = [('Excel файлы', '*.xlsx')]
                                dlg = fld.SaveAs(filetypes = ftypes)
                                file_path = dlg.show()+'.xlsx'
                                t.plant_statistics(mode, section, save = True,
                                                   name=file_path)

                            btn_s = ttk.Button(control,
                                               text='Сохранить как',
                                               command=save_t3)
                            btn_s.grid(row=0, column=3, padx=10, pady=10)
                            
                            def del_frame5():
                                """
                                Данная функция убирает с экрана таблицу отчета и кнопку для 
                                удаления с экрана отчета
                                Автор: Суслова А.А.
                                """
                                data_canvas.destroy()
                                v_scrollbar.destroy()
                                h_scrollbar.destroy()
                                btnsh5.destroy()

                            btnsh5 = ttk.Button(control, text='Очистить', command=del_frame5)
                            btnsh5.grid(row=1, column=0, padx=10, pady=10)

                    btn = ttk.Button(window, text='Выбрать', command=sh_3)
                    btn.pack(anchor="s", padx=10, pady=10)


        btnsh = ttk.Button(control, text='Показать', command=show_text)
        btnsh.grid(row=1, column=2, padx=10, pady=10)

    L1 = ttk.Label(control, text="Создать отчет:")
    L1.grid(row=0, column=0)

    btng = ttk.Button(control, text='Графический', command=graf)
    btnt = ttk.Button(control, text='Текстовый', command=text)
    btng.grid(row=0, column=1, padx=10, pady=10)
    btnt.grid(row=1, column=1, padx=10, pady=10)

    btn = ttk.Button(control, text='На главную', command=clck3)
    btn.grid(row=1, column=3, padx=10, pady=10)

def clck2():
    """
    Функция для изменения темы приложения
    """

    for widgets in root.winfo_children():
        widgets.destroy()

    L1 = ttk.Label(text="Выберите тему:")
    L1.pack(anchor="nw")

    d = ["светлая", "темная"]
    theme = tki.StringVar(value=d[0])
    rad1 = ttk.Radiobutton(root, text=d[0], value=d[0], variable=theme)
    rad2 = ttk.Radiobutton(root, text=d[1], value=d[1], variable=theme)
    rad1.pack(anchor="n")
    rad2.pack(anchor="n")


    L2 = ttk.Label(text="Выберите шрифт:")
    L2.pack(anchor="w")

    languages = ["Times New Roman", "Arial", "Calibri"]
    languages_var = tki.StringVar(value=languages[0])
    combobox1 = ttk.Combobox(textvariable=languages_var,
                             font=font1, values=languages)
    combobox1.pack(anchor="n")

    L2 = ttk.Label(text="Выберите размер шрифта:")
    L2.pack(anchor="w")

    pt = [14, 15, 16, 17, 18, 19, 20, 21, 22]
    pt_var = tki.StringVar(value=pt[2])
    combobox2 = ttk.Combobox(textvariable=pt_var, font=font1, values=pt)
    combobox2.pack(anchor="n")

    def clck4():
        """Функция для применения настроек выбора темы"""
        lang = languages_var.get()
        pt1 = pt_var.get()
        font1.config(family=lang, size=int(pt1))
        th=theme.get()
        if th == "светлая":
            light()
        else:
            dark()

    btn = ttk.Button(root, text='Применить', command=clck4)
    btn.pack(anchor="s", padx=10, pady=10)

    btn = ttk.Button(root, text='На главную', command=clck3)
    btn.pack(anchor="se", padx=10, pady=10)

def clck3():
    """Функция для возврата на главную страницу"""
    for widgets in root.winfo_children():
        widgets.destroy()

    btn1 = ttk.Button(root, text='Редактировать датабазу', command=clck)
    btn2 = ttk.Button(root, text='Создать отчет', command=clck1)
    btn3 = ttk.Button(root, text='Изменить тему', command=clck2)
    btn1.place(x=200, y=150)
    btn2.place(x=250, y=230)
    btn3.place(x=245, y=300)

def dark():
    """
    Функция для установки темной темы
    """
    b_g='#321E25'
    b_c='#8B4E5E'
    t_c='#E894A7'

    root.config(background=b_g)
    ttk.Style().configure("TButton",  font=font1, foreground=b_g,
                          padding=6, background=b_g)
    ttk.Style().configure("TEntry",  font=font1, foreground=b_g,
                          padding=3, background=b_g)
    ttk.Style().configure("TCombobox",  font=font1, foreground=b_g,
                          padding=6, background=b_c)
    ttk.Style().configure("TLabel",  font=font1, foreground=t_c,
                          padding=6, background=b_g)
    ttk.Style().configure("TFrame",  font=font1, foreground=t_c,
                          padding=6, background=b_g)
    ttk.Style().configure("TRadiobutton",  font=font1, foreground=t_c,
                          padding=6, background=b_g)

def light():
    """
    Функция для установки светлой темы
    """
    b_g='#B1D182'
    b_c='#688F4E'
    t_c='#2B463C'
    root.config(background=b_g)
    ttk.Style().configure("TButton",  font=font1, foreground=t_c,
                          padding=6, background=b_g)
    ttk.Style().configure("TEntry",  font=font1, foreground=t_c,
                          padding=3, background=b_g)
    ttk.Style().configure("TCombobox",  font=font1, foreground=t_c,
                          padding=6, background=b_c)
    ttk.Style().configure("TLabel",  font=font1, foreground=t_c,
                          padding=6, background=b_g)
    ttk.Style().configure("TFrame",  font=font1, foreground=t_c,
                          padding=6, background=b_g)
    ttk.Style().configure("TRadiobutton",  font=font1, foreground=t_c,
                          padding=6, background=b_g)


database = pd.DataFrame([])
height = database.shape[0]
width = database.shape[1]
entry_widgets = []
row = []

#print(os.path.abspath(""))
root = tki.Tk() # Запуск интерпретатора tcl/tk и создание базового окна
root.title('Оранжерея')
root.iconbitmap(s+"/images/flower.ico")
root.geometry('700x500') # горизонтально X вертикально и в т. (60,80)


root.config(background='#B1D182')

font1 = font.Font(family="Times New Roman", size=16)
ttk.Style().configure("TButton", font=font1, foreground='#2B463C',
                      padding=6, background='#688F4E')
ttk.Style().configure("TEntry", font=font1, foreground='#2B463C',
                      padding=3, background='#688F4E')
ttk.Style().configure("TCombobox",  font=font1, foreground='#2B463C',
                      padding=6, background='#688F4E')
ttk.Style().configure("TLabel",  font=font1, foreground='#2B463C', padding=6,
                      background='#B1D182')
ttk.Style().configure("TFrame",  font=font1, foreground='#2B463C', padding=6,
                      background='#B1D182')
ttk.Style().configure("TRadiobutton",  font=font1, foreground='#2B463C',
                      padding=6, background='#B1D182')

btn_1 = ttk.Button(root, text='Редактировать датабазу', command=clck)
btn_2 = ttk.Button(root, text='Создать отчет', command=clck1)
btn_3 = ttk.Button(root, text='Изменить тему', command=clck2)
btn_1.place(x=200, y=150)
btn_2.place(x=250, y=230)
btn_3.place(x=245, y=300)

root.mainloop() # Запуск цикла обработки событий
