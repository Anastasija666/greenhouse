"""В данном модуле расположены текстовые отчеты"""
import pandas as pd

def employee_count(mode:str="стандартный", save:bool=False, \
name:str="ОТЧЁТ О КОЛИЧЕСТВЕ СОТРУДНИКОВ.xlsx")->list[pd.DataFrame, pd.DataFrame]:
    '''
    
    Parameters
    ----------
    mode : str, optional, default = "стандартный"
        режим работы функции, их 3, ошибка в написании расценивается как "стандартный":
            "стандартный" - подсчет всех нанятых сотрудников
            "рабочий" - подсчет сотрудников со статусом "работает"
            "платежный" - подсчет сотрудников, ожидающих зарплату

    save : bool, optional, default = False
        флаг, указывающий на сохранение отчёта по адресу 
        output\\{name}

    name : str, optional, default = "ОТЧЁТ О КОЛИЧЕСТВЕ СОТРУДНИКОВ.xlsx"
        имя файла

    Returns
    -------
    list[pd.DataFrame, pd.DataFrame]
        данная функция возвращает лист, содержащий 2 таблицы с отчетом
    
    Author: Зайцева Д.В.
    '''
    with open("data\\staff.pckl", "rb") as file:
        staff = pd.read_pickle(file)
    if mode == "рабочий":
        staff = staff[(staff.СТАТУС == 'работает')]
    elif mode == "платёжный":
        staff = staff[(staff.СТАТУС == 'работает') |\
        (staff.СТАТУС == 'оплачиваемый отпуск')]
    else:
        mode = "стандартный"
    tb_1 = pd.pivot_table(staff, values='СТАТУС', index='Н_ОТС', \
    columns='ДОЛЖНОСТЬ', aggfunc= len)
    s_1 = tb_1.sum(axis = 1, skipna = True)
    su = pd.DataFrame([s_1.sum()], index=["ВСЕГО"])
    s_1 = pd.concat([s_1, su])
    l = [tb_1, s_1]
    if save:
        writer = pd.ExcelWriter(name, engine='xlsxwriter')
        pd.DataFrame([mode], index=["режим"]).to_excel(writer,sheet_name="ОТЧЁТ"\
        ,startrow=0 , startcol=0, header=False)
        l[0].to_excel(writer,sheet_name="ОТЧЁТ",startrow=1 , startcol=0)
        col = len(l[0].columns)+1
        l[1].to_excel(writer,sheet_name="ОТЧЁТ",startrow=1 , startcol=col, header=False)
        writer.save()
    return l[0], l[1]

def salary_report(mode:str="стандартный", save:bool=False, \
name:str="ОТЧЁТ О ЗАРПЛАТЕ.xlsx")->list[pd.DataFrame, pd.DataFrame]:
    '''      
    
    Parameters
    ----------
    mode : str, optional, default = "стандартный"
        режим работы функции, их 2, ошибка в написании расценивается как "стандартный":
            "стандартный" - подсчет зарплаты всех сотрудников, кому она положена
            "отпускные" - подсчет стоимости оплачиваемого отпуска сотрудников

    save : bool, optional, default = False
        флаг, указывающий на сохранение отчёта по адресу 
        output\\{name}

    name : str, optional, default = "ОТЧЁТ О ЗАРПЛАТЕ.xlsx"
        имя файла

    Returns
    -------
    list[pd.DataFrame, pd.DataFrame]
        данная функция возвращает лист, содержащий 2 таблицы с отчетом
    
    Author: Зайцева Д.В.
    '''
    with open("data\\staff.pckl", "rb") as file:
        staff = pd.read_pickle(file)
    with open("data\\posts.pckl", "rb") as file:
        posts = pd.read_pickle(file)
    if mode == "отпускные":
        staff = staff[(staff.СТАТУС == 'оплачиваемый отпуск')]
    else:
        mode = "стандартный"
        staff = staff[(staff.СТАТУС == 'работает') | (staff.СТАТУС == 'оплачиваемый отпуск')]
    rep = pd.merge(staff, posts, on='ДОЛЖНОСТЬ', how='left')
    rep = rep[['Н_ОТС', 'ФАМИЛИЯ', 'ИМЯ', 'ОТЧЕСТВО', 'ЗАРПЛАТА_Br']]
    rep = rep.sort_values(by = ['Н_ОТС', 'ФАМИЛИЯ', 'ИМЯ', 'ОТЧЕСТВО'])
    rep.reset_index(drop=True, inplace=True)
    ind = rep.Н_ОТС.unique()
    sec_rep = {}
    for i in ind:
        sec_rep["отсек "+str(i)] = rep[rep.Н_ОТС == i][['ЗАРПЛАТА_Br']].sum()[0]
    sec_rep["итог"] = rep[['ЗАРПЛАТА_Br']].sum()[0]
    l = [rep, pd.DataFrame({'СУММА':sec_rep.values()}, index=sec_rep.keys())]
    if save:
        writer = pd.ExcelWriter(name,engine='xlsxwriter')
        pd.DataFrame([mode], index=["режим"]).to_excel(writer,sheet_name="ОТЧЁТ"\
        ,startrow=0 , startcol=0, header=False)
        l[0].to_excel(writer,sheet_name="ОТЧЁТ",startrow=1 , startcol=0, index=False)
        col = len(l[0].columns)
        l[1].to_excel(writer,sheet_name="ОТЧЁТ",startrow=1 , startcol=col)
        writer.save()
    return l[0], l[1]


def plant_selling_revenue_report(mode:str="стандартный", section:str="все",\
save:bool=False, name:str="ОТЧЁТ О ВЫРУЧКЕ С ПРОДАЖ.xlsx")->\
list[pd.DataFrame,pd.DataFrame]:
    '''
    
    Parameters
    ----------
    mode : str, optional, default = "стандартный"
        режим работы функции, их 3, ошибка в написании расценивается как "стандартный":
            "стандартный" - подсчет выручки со всех растений
            "{ВИД_НАЗВ}" (пример "Орхидея")  - подсчет выручки с 
            растений определённого вида
            "ВЫРУЧКА {>, <, =, <=, >=}{число}" (пример "ВЫРУЧКА >100") - подсчет
            и показ выручки, удовлетворяющей определённому условию
    
    section : str, optional, default = "все"
        режим работы функции, их 2, ошибка в написании расценивается как "все":
            "все" - подсчет выручки со всех отделов
            "{номер отдела}" (пример "101") - подсчет и показ выручки конкретного отдела
    
    save : bool, optional, default = False
        флаг, указывающий на сохранение отчёта по адресу 
        output\\{name}

    name : str, optional, default = "ОТЧЁТ О ВЫРУЧКЕ С ПРОДАЖ.xlsx"
        имя файла

    Returns
    -------
    list[pd.DataFrame, pd.DataFrame]
        данная функция возвращает лист, содержащий 2 таблицы с отчетом
    
    Author: Зайцева Д.В.
    '''
    with open("data\\trade_plants.pckl", "rb") as file:
        trade_plants = pd.read_pickle(file)
    with open("data\\species_supplier.pckl", "rb") as file:
        species_supplier = pd.read_pickle(file)
    trade_plants['ВЫРУЧКА'] = trade_plants['ЦЕНА_ПРОД']*trade_plants['ПРОД_ШТУКА']
    trade_plants['ВЫРУЧКА'] -= trade_plants['ЦЕНА_ЗАК']*trade_plants['ЗАК_ПАКЕТ']
    if section != "все":
        if section not in [str(x) for x in trade_plants.Н_ОТС.unique()]:
            section = "все"
        else:
            trade_plants = trade_plants[trade_plants.Н_ОТС == int(section)]
    if mode in species_supplier.values:
        mode = species_supplier[species_supplier['ВИД_НАЗВ']== mode].values[0][0]

    if mode in species_supplier.ВИД_НАЗВ.values:
        trade_plants = trade_plants[trade_plants.ВИД_НАЗВ == mode]
    elif mode[:7] == "ВЫРУЧКА" and (mode[8] in ['>', '=', '<'] or\
    mode[8:10] in ['>=', '<=']):
        if mode[9] == '=':
            cw_n = mode[10:].strip(' ')
        else:
            cw_n = mode[9:].strip(' ')
        try:
            n = int(cw_n)
            if mode[9] == '=':
                if mode[8:10] == '>=':
                    trade_plants = trade_plants[trade_plants.ВЫРУЧКА >= n]
                else:
                    trade_plants = trade_plants[trade_plants.ВЫРУЧКА <= n]
            else:
                match mode[8]:
                    case '<':
                        trade_plants = trade_plants[trade_plants.ВЫРУЧКА < n]
                    case '=':
                        trade_plants = trade_plants[trade_plants.ВЫРУЧКА == n]
                    case '>':
                        trade_plants = trade_plants[trade_plants.ВЫРУЧКА > n]
        except ValueError:
            mode = "стандартный"

    if trade_plants.empty and save:
        ans = input("Под это условие не подходит ни одна строка отчёта. "+
                    "Вы всё ещё хотите сохранить его?(да/нет)")
        if ans == "да":
            writer = pd.ExcelWriter("output\\"+name, engine='xlsxwriter')
            pd.DataFrame([mode], index=["режим"]).to_excel(writer,sheet_name="ОТЧЁТ"\
            ,startrow=0 , startcol=0, header=False)
        return []
    if trade_plants.empty and not save:
        print("Под это условие не подходит ни одна строка отчёта.")
        return []

    rep = trade_plants[['Н_ОТС', 'ВИД_НАЗВ', 'СОРТ_НАЗВ', 'ВЫРУЧКА']]
    rev_rep = {}
    if section == "все":
        ind = rep.Н_ОТС.unique()
        for i in ind:
            rev_rep["отсек "+str(i)] = rep[rep.Н_ОТС == i][['ВЫРУЧКА']].sum()[0]
    rev_rep["итог"] = rep[['ВЫРУЧКА']].sum()[0]
    l = [rep, pd.DataFrame({'СУММА':rev_rep.values()}, index=rev_rep.keys())]
    if save:
        writer = pd.ExcelWriter(name, engine='xlsxwriter')
        startrow = 1
        if section != "все":
            pd.DataFrame([mode, section], index=["режим", "отсек"]).to_excel(writer,\
            sheet_name="ОТЧЁТ",startrow=0 , startcol=0, header=False)
            startrow = 2
        else:
            pd.DataFrame([mode], index=["режим"]).to_excel(writer,sheet_name="ОТЧЁТ"
                                        ,startrow=0 , startcol=0, header=False)
        l[0].to_excel(writer,sheet_name="ОТЧЁТ",startrow=startrow , startcol=0, index=False)
        col = len(l[0].columns)
        l[1].to_excel(writer,sheet_name="ОТЧЁТ",startrow=startrow , startcol=col)
        writer.save()
    return l[0], l[1]

def company_supply_cost_report(save:bool=False, \
name:str="ОТЧЁТ О СТОИМОСТИ ПОСТАВОК.xlsx")->list[pd.DataFrame, pd.DataFrame]:
    '''
    
    Parameters
    ----------
    save : bool, optional, default = False
        флаг, указывающий на сохранение отчёта по адресу 
        output\\{name}
    
    name : str, optional, default = "ОТЧЁТ О СТОИМОСТИ ПОСТАВОК.xlsx"
        имя файла
    
    Returns
    -------
    list[pd.DataFrame, pd.DataFrame]
        данная функция возвращает лист, содержащий 2 таблицы с отчетом
    
    Author: Зайцева Д.В.
    '''
    with open("data\\trade_plants.pckl", "rb") as file:
        trade_plants = pd.read_pickle(file)
    with open("data\\species_supplier.pckl", "rb") as file:
        species_supplier = pd.read_pickle(file)
    rep = pd.merge(trade_plants, species_supplier, on='ВИД_НАЗВ', how='left')
    rep['СТОИМОСТЬ'] = rep['ЦЕНА_ЗАК']*rep['ЗАК_ПАКЕТ']
    rep = rep[['ПОСТАВЩИК', 'ВИД_НАЗВ', 'СОРТ_НАЗВ', 'СТОИМОСТЬ']]
    rep = rep.sort_values(by = ['ПОСТАВЩИК'])
    rep.reset_index(drop=True, inplace=True)
    ind = rep.ПОСТАВЩИК.unique()
    com_rep = {}
    for i in ind:
        com_rep[str(i)] = rep[rep.ПОСТАВЩИК == i][['СТОИМОСТЬ']].sum()[0]
    com_rep["итог"] = rep[['СТОИМОСТЬ']].sum()[0]
    l = [rep, pd.DataFrame({'СУММА':com_rep.values()}, index=com_rep.keys())]
    if save:
        writer = pd.ExcelWriter(name, engine='xlsxwriter')
        l[0].to_excel(writer,sheet_name="ОТЧЁТ",startrow=0 , startcol=0, index=False)
        col = len(l[0].columns)
        l[1].to_excel(writer,sheet_name="ОТЧЁТ",startrow=0 , startcol=col)
        writer.save()
    return l[1]

def plant_statistics(mode:str="стандартный", section:str="все",save:bool=False, \
name:str="СТАТИСТИЧЕСКИЙ ОТЧЁТ О РАСТЕНИЯХ.xlsx")->list[pd.DataFrame,pd.DataFrame]:
    '''
    
    Parameters
    ----------
    mode : str, optional, default = "стандартный"
        режим работы функции, их 3, ошибка в написании расценивается как "стандартный":
            "стандартный" - подсчет выручки со всех растений
            "частотность цветов"  - подсчет статистики по качественным переменным
            "статистика цен" - подсчет статистики по количественным переменным
    
    section : str, optional, default = "все"
        режим работы функции, их 2, ошибка в написании расценивается как "все":
            "все" - подсчет статистики растений всех отделов
            "{номер отдела}" (пример "101") - подсчет и показ статистики конкретного отдела
    
    save : bool, optional, default = False
        флаг, указывающий на сохранение отчёта по адресу 
        output\\{name}
    
    name : str, optional, default = "СТАТИСТИЧЕСКИЙ ОТЧЁТ О РАСТЕНИЯХ.xlsx"
        имя файла
    
    Returns
    -------
    list[pd.DataFrame, pd.DataFrame]
        данная функция возвращает лист, содержащий 2 таблицы с отчетом
    
    Author: Зайцева Д.В.
    '''
    with open("data\\trade_plants.pckl", "rb") as file:
        trade_plants = pd.read_pickle(file)
        trade_plants = trade_plants.sort_values(by = ['ВИД_НАЗВ', 'СОРТ_НАЗВ'],
                                                ascending = True)
        trade_plants.reset_index(drop=True, inplace=True)
    if section != "все":
        if section not in [str(x) for x in trade_plants.Н_ОТС.unique()]:
            section = "все"
        else:
            trade_plants = trade_plants[trade_plants.Н_ОТС == int(section)]
    l = [pd.DataFrame(), pd.DataFrame()]
    if mode in ("стандартный", "статистика цен"):
        p = list(trade_plants.ЦЕНА_ЗАК)
        me_i = float(trade_plants[["ЦЕНА_ЗАК"]].mean())
        dis_i = sum((x-me_i)**2 for x in p)
        dis_i = dis_i/len(p)
        dis_i = round(dis_i**0.5,2)
        me_i = round(me_i, 2)
        p = list(trade_plants.ЦЕНА_ПРОД)
        me_p = float(trade_plants[["ЦЕНА_ПРОД"]].mean())
        dis_p = sum((x-me_p)**2 for x in p)
        dis_p = dis_p/len(p)
        dis_p = round(dis_p**0.5, 2)
        me_p = round(me_p, 2)
        l[0] = pd.DataFrame({'МИН': [round(float(trade_plants[["ЦЕНА_ЗАК"]].min()), 2),\
        round(float(trade_plants[["ЦЕНА_ПРОД"]].min()),2)],\
        'МАКС':[round(float(trade_plants[["ЦЕНА_ЗАК"]].max()),2),\
        round(float(trade_plants[["ЦЕНА_ПРОД"]].max()),2)],'СРЕД':[me_i, me_p],\
        'ОТКЛОН':[round(float(trade_plants[["ЦЕНА_ЗАК"]].std()), 2),\
        round( float(trade_plants[["ЦЕНА_ПРОД"]].std()), 2)],'ДИСП':[dis_i, dis_p]},\
        index=["ЦЕНА_ЗАК", "ЦЕНА_ПРОД"])
    if mode in ("стандартный", "частотность цветов"):
        ind = list(range(len(trade_plants.index)))
        category_names = [ trade_plants['ВИД_НАЗВ'].values[i]+ " " +
                          trade_plants['СОРТ_НАЗВ'].values[i] for i in ind]
        s = int(sum(trade_plants.ПРОД_ШТУКА))
        data = {'КОЛ-ВО': [int(x) for x in trade_plants.ПРОД_ШТУКА], \
        '%':[ round(int(x)*100/s, 2) for x in trade_plants.ПРОД_ШТУКА]}
        l[1] = pd.DataFrame(data, index=category_names)
    if save:
        writer = pd.ExcelWriter(name, engine='xlsxwriter')
        startrow = 1
        if section != "все":
            pd.DataFrame([mode, section], index=["режим", "отсек"]).to_excel(writer,\
            sheet_name="ОТЧЁТ",startrow=0 , startcol=0, header=False)
            startrow = 2
        else:
            pd.DataFrame([mode], index=["режим"]).to_excel(writer,sheet_name="ОТЧЁТ"
                                        ,startrow=0 , startcol=0, header=False)
        if mode in ("стандартный", "статистика цен"):
            l[0].to_excel(writer,sheet_name="ОТЧЁТ",startrow=startrow , startcol=0)
        if mode in ("стандартный", "частотность цветов"):
            if mode == "частотность цветов":
                row = startrow
            else:
                row = startrow + len(l[0])+1
            l[1].to_excel(writer,sheet_name="ОТЧЁТ",startrow=row, startcol=0)
        writer.save()
    return l[0], l[1]
