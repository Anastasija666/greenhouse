# -*- coding: utf-8 -*-
import os
import pandas as pd

def input_database(name:str="ОРАНЖЕРЕЯ_ПИТОН.xlsx"):
    '''
    Parameters
    ----------
    name : str
        В name хранится название файла с данными

    Returns
    -------
    None
    В данной функции записываются данные из файла-книги в отденьные .pckl файлы.
    author: Зайцева Д.В.
    '''
    rerun:bool = False
    if not(os.path.exists("data\\"+name)) and (not os.path.exists("data\\posts.pckl") \
    or not os.path.exists("data\\staff.pckl") \
    or not os.path.exists("data\\species_supplier.pckl") \
    or not os.path.exists("data\\trade_plants.pckl")):
        print("Дата база не загружена полностью."+
              "\nИсходный файл не был обнаружен по адресу work\\data\\"+name)
        while not os.path.exists("data\\"+name):
            name = input("Пожалуйста, введите имя файла: ")
        rerun = True
    elif (not os.path.exists("data\\posts.pckl") \
    or not os.path.exists("data\\staff.pckl") \
    or not os.path.exists("data\\species_supplier.pckl") \
    or not os.path.exists("data\\trade_plants.pckl")):
        rerun = True
    if rerun:
        print("Начало загрузки данных.")
        posts = pd.read_excel("data\\"+name, 0)
        posts.set_index('ДОЛЖНОСТЬ')
        with open("data\\posts.pckl", "wb") as file:
            posts.to_pickle(file)
        staff = pd.read_excel("data\\"+name, 1)
        staff.set_index('Н_СОТР')
        with open("data\\staff.pckl", "wb") as file:
            staff.to_pickle(file)
        species_supplier = pd.read_excel("data\\"+name, 2)
        species_supplier.set_index('ВИД_НАЗВ')
        with open("data\\species_supplier.pckl", "wb") as file:
            species_supplier.to_pickle(file)
        trade_plants = pd.read_excel("data\\"+name, 3)
        trade_plants.set_index('Н_РАСТ')
        with open("data\\trade_plants.pckl", "wb") as file:
            trade_plants.to_pickle(file)
        print("Загрузка данных завершена.")
