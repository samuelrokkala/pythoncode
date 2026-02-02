# -*- coding: utf-8 -*-
"""
Created on Mon Sep 18 10:51:53 2023

@author: Samuel.Rokkala
"""

# -*- coding: utf-8 -*-
import openpyxl
import requests
import re
import os

 

directory = "C:\\Users\\samuel.rokkala\\Downloads\\Scrape\\"
xl_obj = openpyxl.load_workbook(directory + "Turritella Master Document Register.xlsx")
sht_obj = xl_obj["P&ID"]
link_list = []
link_list_alt = []
for row in range(3, sht_obj.max_row+1):
    link_list.append(str(sht_obj["L"+str(row)].value)+"/"+str(sht_obj["C"+str(row)].value))
    link_list_alt.append(str(sht_obj["L"+str(row)].value))

 
#for x in range(len(link_list)):
for x in range(30):
    link_list[x]=link_list[x].replace("direct/details", "get/downloads")
    file_name = re.split('/', link_list[x])[-2]
    try:
        r = requests.get(link_list[x], allow_redirects=True, stream=True)
        print(link_list[x])
        with open(directory + file_name, "wb") as pdf:
            for chunk in r.iter_content(chunk_size=1024):
                if chunk:
                    pdf.write(chunk)
        print(os.path.getsize(directory+file_name))
        if os.path.getsize(directory+file_name) < 1024:
            os.remove(directory+file_name)
            print("Did not get full info from: " + file_name)
    except Exception as e:
        print("Failed to create file: " + file_name)
    try:
        r = requests.get(link_list_alt[x], allow_redirects=True, stream=True)
        print(link_list_alt[x])
        with open(directory + file_name+ '_alt', "wb") as pdf:
            for chunk in r.iter_content(chunk_size=1024):
                if chunk:
                    pdf.write(chunk)
        if os.path.getsize(directory+file_name) < 1024:
            os.remove(directory+file_name)
            print("Did not get full info from: " + file_name)
    except Exception as e:
        print("Failed to create file: " + file_name)