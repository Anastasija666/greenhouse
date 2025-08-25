'''
This module provides functions for data visualization and analysis
'''
# import os
import matplotlib.pyplot as plt
import pandas as pd


def plot_salaries(save: bool = False):
    '''
    Parameters
    ----------
    save : bool, optional, default = False
        Flag indicating whether to save the report to the file
        "graphics/зарплата_по_должности.png"

    Returns
    -------
    None
    This function generates a visualization of the Salary-Job Title relationship
    using plt.Figure

    Author: Швыркина А.Ю.
    '''
    with open("data\\posts.pckl", "rb") as file:
        posts = pd.read_pickle(file)
    job_titles = posts.ДОЛЖНОСТЬ.values
    salaries = posts.ЗАРПЛАТА_Br.values
    plt.figure()
    plt.bar(range(len(job_titles)), salaries, align='center')
    plt.xticks(range(len(job_titles)), job_titles, rotation=0)
    plt.title("Зарплата сотрудников")
    plt.xlabel("Должность")
    plt.ylabel("Зарплата")
    for i, salary in enumerate(salaries):
        plt.text(i, salary, str(salary),
                 color='black',
                 fontweight='bold',
                 horizontalalignment='center',
                 verticalalignment='bottom')

    plt.tight_layout()
    if save:
        plt.savefig('graphics/зарплата_по_должности.png')
    plt.show()
    plt.close()


def plot_flower_histogram(save: bool = False):
    '''

    Parameters
    ----------
    save : bool, optional, default = False
        флаг, указывающий на сохранение отчёта по адресу
        graphics/количество_цветов.png

    Returns
    -------
    None
    В данной функции генерируется визуализация количества цветов разных сортов
    с помощью plt.Figure

    Author: Швыркина А.Ю.
    '''
    with open("data\\trade_plants.pckl", "rb") as file:
        trade_plants = pd.read_pickle(file)
        trade_plants = trade_plants.sort_values(by=['ВИД_НАЗВ', 'СОРТ_НАЗВ'],
                                                ascending=True)
        trade_plants.reset_index(drop=True, inplace=True)

    ind = trade_plants.index
    data = []
    for i in ind:
        data += [i] * trade_plants['ПРОД_ШТУКА'].values[i]
    category_names = [trade_plants['ВИД_НАЗВ'].values[i] + " " +
                      trade_plants['СОРТ_НАЗВ'].values[i] for i in ind]
    category_counts = list(ind)
    fig, category_plot = plt.subplots()
    category_plot.hist(data, bins=len(category_counts), rwidth=0.8)
    category_plot.set_xticks(range(len(category_counts)))
    category_plot.set_xticklabels(category_names, rotation=90)
    category_plot.set_title('Категоризированная гистограмма цветов')
    category_plot.set_xlabel('Цветы')
    category_plot.set_ylabel('Количество цветов')
    if save:
        fig.savefig('graphics/количество_цветов.png', bbox_inches='tight')
    plt.tight_layout()
    plt.show()
    plt.close(fig)


def supplier_profit(save: bool = False):
    '''

    Parameters
    ----------
    save : bool, optional, default = False
        флаг, указывающий на сохранение отчёта по адресу
        graphics/прибыль_поставщика.png

    Returns
    -------
    None
    В данной функции генерируется визуализация выручки, полученной с товара
    разных поставщиков с помощью plt.Figure

    Author: Швыркина А.Ю.
    '''
    with open("data\\trade_plants.pckl", "rb") as file:
        trade_plants = pd.read_pickle(file)
    with open("data\\species_supplier.pckl", "rb") as file:
        species_supplier = pd.read_pickle(file)
    trade_plants['ВЫРУЧКА'] = trade_plants['ЦЕНА_ПРОД'] * trade_plants['ПРОД_ШТУКА']

    trade_plants['ВЫРУЧКА'] -= trade_plants['ЦЕНА_ЗАК'] * trade_plants['ЗАК_ПАКЕТ']
    rep = pd.merge(trade_plants, species_supplier, on='ВИД_НАЗВ', how='left')
    ind = rep.ПОСТАВЩИК.unique()
    com_rep = {}
    for i in ind:
        com_rep[str(i)] = rep[rep.ПОСТАВЩИК == i]['ВЫРУЧКА']
    data = com_rep.values()
    lab = com_rep.keys()
    fig, ax_figure = plt.subplots()
    ax_figure.boxplot(data)
    plt.xticks([i + 1 for i in range(len(lab))], lab, rotation=0)
    ax_figure.set_title('Категоризированная диаграмма Бокса-Вискера')
    ax_figure.set_xlabel('Поставщик')
    ax_figure.set_ylabel('Выручка')
    if save:
        fig.savefig('graphics/прибыль_поставщика.png')
    plt.show()
    plt.close(fig)


def section_post(save: bool = False):
    '''

    Parameters
    ----------
    save : bool, optional, default = False
        флаг, указывающий на сохранение отчёта по адресу
        graphics/зависимость_должности_и_отсека.png

    Returns
    -------
    None
    В данной функции генерируется визуализация должностей отсеков с помощью
    plt.Figure

    Author: Швыркина А.Ю.
    '''
    with open("data\\staff.pckl", "rb") as file:
        staff = pd.read_pickle(file)
    staff_numbers = [str(o) for o in staff.Н_ОТС.values]
    staff_positions = staff.ДОЛЖНОСТЬ.values
    plt.figure()
    colors = ['r', 'g', 'b', 'c', 'm', 'y', 'k']
    markers = ['o', 'o', 'o', 'o', 'o', '8', 's', 'p', '*', 'h', 'H', 'D', 'd', 'P', 'X']
    unique_positions = set(staff_positions)
    for i, position in enumerate(unique_positions):
        indices = [j for j, v in enumerate(staff_positions) if v == position]
        position_numbers = [staff_numbers[k] for k in indices]
        plt.scatter(position_numbers,
                    [i] * len(indices),
                    color=colors[i % len(colors)],
                    marker=markers[i % len(markers)],
                    label=position)
    plt.title("Категоризированная диаграмма рассеивания")
    plt.xlabel("Номер отсека")
    plt.ylabel("Должность сотрудника")
    plt.xticks(range(len(set(staff_numbers))), sorted(set(staff_numbers)), rotation=0)
    plt.yticks(range(len(unique_positions)), unique_positions)
    plt.legend()
    plt.tight_layout()
    if save:
        plt.savefig('graphics/зависимость_должности_и_отсека.png')
    plt.show()
    plt.close()
        