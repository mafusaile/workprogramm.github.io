import tkinter as tk
from tkinter import *
from tkinter import filedialog as fd
import screeninfo

monitor = screeninfo.get_monitors()[0]
import openpyxl
from openpyxl import Workbook
from openpyxl.worksheet.page import PageMargins
from openpyxl.styles import Alignment, Font

from docx.enum.text import WD_ALIGN_PARAGRAPH
from tkcalendar import DateEntry
from tkinter import ttk
from connection import *
from tkinter.messagebox import showinfo
import docx
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.shared import Pt, Inches

class MAINPAGE:
    win = tk.Tk()
    style = ttk.Style(win)
    win.title('Рабочий журнал')
    win.state('zoomed')
    screen_height = monitor.height
    screen_width = monitor.width

    def __init__(self):
        super(MAINPAGE, self).__init__()
        self.user = []
        self.new_user = []
        self.requisites_in_db = ['', '', '']
        self.statement_in_db = ['', '', '']
        self.direction_in_db = []
        self.act = ''
        self.samples = []
        self.date = ''
        self.gosts = []
        self.equipment = []
        self.identification_number = int()
        self.placeOfSelection = ()
        self.start_of_testing = ''
        self.current = int(0)
        self.filename = ''
        self.feldshers = []
        self.doctors = []
        self.inspectors = []
        self.staff = []
        self.customer = ''

    def search_direction_vb(self, act: tk.Entry, year):
        act = str(act.get())
        select_directions = f"""SELECT * FROM directions_vb_{year} WHERE act = ?"""
        Database.cursor.execute(select_directions, (act, ))
        directions = Database.cursor.fetchall()
        for data in directions:
            self.direction_in_db.append(data)

    def search_sample(self, type, act: tk.Entry, receipt_date: tk.Entry):
        act = str(act.get())
        receipt_date = str(receipt_date.get())
        year = str(receipt_date)[-4:]
        self.feldshers = []
        self.doctors = []
        self.get_users()
        self.act = act
        self.search_table_vb(type, year)

    def request(self, type):
        [child.destroy() for child in self.win.winfo_children()]
        self.create_menubar()
        win_search = tk.Toplevel(MAINPAGE.win)
        win_search.wm_title('Поиск проб')
        win_search.geometry("400x200+50+200")
        tk.Label(win_search, text='Акт №:', font='20').grid(row=0, column=0)
        act = tk.Entry(win_search, font='20', width=15)
        act.grid(row=0, column=1, padx=5, pady=20)
        tk.Label(win_search, text='Дата поступления:', font='20').grid(row=1, column=0)
        receipt_date = DateEntry(win_search, font='20', width=15, date_pattern='dd-mm-YYYY')
        receipt_date.grid(row=1, column=1, pady=5)
        btn = tk.Button(win_search, text='Поиск', font='20', command=lambda: self.search_sample(type, act, receipt_date))
        btn.grid(row=2, column=1)

    def get_all_data_into_table_vb(self, year, table):
        self.samples = []
        select_samples = f"""SELECT * FROM {table}_vb_{year}"""
        Database.cursor.execute(select_samples)
        search_samples = Database.cursor.fetchall()
        for sample in search_samples:
            self.samples.append(list(sample))

    def get_data_into_table_water_vb(self, year):
        select_samples = f"""SELECT * FROM water_vb_{year} WHERE act = ?"""
        Database.cursor.execute(select_samples, (self.act,))
        search_samples = Database.cursor.fetchall()
        for sample in search_samples:
            self.samples.append(list(sample))

    def get_data_into_table_mold_yeast_vb(self, year):
        select_samples = f"""SELECT * FROM mold_yeast_vb_{year} WHERE act = ?"""
        Database.cursor.execute(select_samples, (self.act,))
        search_samples = Database.cursor.fetchall()
        for sample in search_samples:
            self.samples.append(list(sample))

    def get_data_into_table_bgkp_vb(self, year):
        select_samples = f"""SELECT * FROM bgkp_vb_{year} WHERE act = ?"""
        Database.cursor.execute(select_samples, (self.act,))
        search_samples = Database.cursor.fetchall()
        for sample in search_samples:
            self.samples.append(list(sample))

    def get_data_into_table_pkf_vb(self, year):
        select_samples = f"""SELECT * FROM pkf_vb_{year} WHERE act = ?"""
        Database.cursor.execute(select_samples, (self.act,))
        search_samples = Database.cursor.fetchall()
        for sample in search_samples:
            self.samples.append(list(sample))

    def get_data_into_table_listeria_vb(self, year):
        select_samples = f"""SELECT * FROM listeria_vb_{year} WHERE act = ?"""
        Database.cursor.execute(select_samples, (self.act,))
        search_samples = Database.cursor.fetchall()
        for sample in search_samples:
            self.samples.append(list(sample))

    def get_data_into_table_kmafanm_vb(self, year):
        select_samples = f"""SELECT * FROM kmafanm_vb_{year} WHERE act = ?"""
        Database.cursor.execute(select_samples, (self.act,))
        search_samples = Database.cursor.fetchall()
        for sample in search_samples:
            self.samples.append(list(sample))

    def get_data_into_table_staphylococcus_vb(self, year):
        select_samples = f"""SELECT * FROM staphylococcus_vb_{year} WHERE act = ?"""
        Database.cursor.execute(select_samples, (self.act,))
        search_samples = Database.cursor.fetchall()
        for sample in search_samples:
            self.samples.append(list(sample))
    def reload_add_new_user(self):
        [child.destroy() for child in self.win.winfo_children()]
        self.create_menubar()
        self.add_new_user()

    def reload_delete_user(self):
        [child.destroy() for child in self.win.winfo_children()]
        self.create_menubar()
        self.delete_user()

    def reload_registration_form(self):
        [child.destroy() for child in self.win.winfo_children()]
        self.registration_form()

    def reload_create_direction_vb(self):
        [child.destroy() for child in self.win.winfo_children()]
        self.create_direction_vb()

    def get_date(self, year):
        act = self.act
        select_date = f"""SELECT receiptDate FROM directions_vb_{year} WHERE act = ?"""
        Database.cursor.execute(select_date, (act, ))
        self.date = str(Database.cursor.fetchone())

    def update_data_into_table_vb(self, type, feldsher: tk.Entry, doctor: tk.Entry, year):
        self.get_date(year)
        date = self.date[2:-3].split('.')
        feldsher = str(feldsher.get())
        doctor = str(doctor.get())
        month = ''
        if int(date[1]) < 9:
            month = '0' + str(int(date[1]) + int(1))
        elif date[1] == '12':
            month = '01'
        else:
            month = str(int(date[1]) + int(1))
        if type == 'bgkp':
            if len(self.act) > 0:
                if (date[0] == '31' and date[1] in ['01', '03', '05', '07', '08', '10', '12'] or date[0] == '30'
                        and date[1] in ['04', '06', '09', '11'] or date[0] == '28' and date[1] == '02' or date[0] == '29'
                        and date[1] == '02'):
                    koda_Kessler = date[0] + '.' + date[1] + '-01.' + month + ' н/р'
                    endDate = '01.' + month + '.' + date[2]
                else:
                    koda_Kessler = date[0] + '.' + date[1] + '-' + str(int(date[0])+int(1)) + '.' + date[1] + ' н/р'
                    endDate = str(int(date[0]) + int(1)) + '.' + date[1] + '.' + date[2]
                endo = '-'
                identification = '-'
                result = 'БГКП н/о'
                new_data = (koda_Kessler, endo, identification, endDate, result, feldsher, doctor, self.act)
                update_data_into_table_bgkp_vb = f"""UPDATE bgkp_vb_{year} SET KODA_Kessler = ?, ENDO = ?, identification = ?, 
                endDate = ?, result = ?, feldsher = ?, doctor = ? where act = ?"""
                Database.cursor.execute(update_data_into_table_bgkp_vb, new_data)
            else:
                showinfo('Ошибка', 'Такого номера акта отбора не существует')
            Database.db.commit()
        if type == 'pkf':
            if len(self.act) > 0:
                if (date[0] == '31' and date[1] in ['01', '03', '05', '07', '08', '10', '12'] or date[0] == '30'
                        and date[1] in ['04', '06', '09', '11'] or date[0] == '28' and date[1] == '02' or date[0] == '29'
                        and date[1] == '02'):
                    zpv = date[0] + '.' + date[1] + '- 01.' + month
                    selenite = '01.' + month + '-02.' + month
                    vsak_ploskireva_endo = '02.' + month + '-04.' + month + ' н/р'
                    endDate = '04.' + month + '.' + date[2]
                elif (date[0] == '30' and date[1] in ['01', '03', '05', '07', '08', '10', '12'] or date[0] == '29'
                      and date[1] in ['04', '06', '09', '11'] or date[0] == '27' and date[1] == '02'):
                    zpv = date[0] + '.' + date[1] + '-' + str(int(date[0]) + int(1)) + '.' + date[1]
                    selenite = str(int(date[0]) + int(1)) + '.' + date[1] + '-01.' + month
                    vsak_ploskireva_endo = '01.' + month + '- 03.' + month + ' н/р'
                    endDate = '03.' + month + '.' + date[2]
                elif (date[0] == '29' and date[1] in ['01', '03', '05', '07', '08', '10', '12'] or date[0] == '28'
                      and date[1] in ['04', '06', '09', '11'] or date[0] == '26' and date[1] == '02'):
                    zpv = date[0] + '.' + date[1] + '-' + str(int(date[0]) + int(1)) + '.' + date[1]
                    selenite = str(int(date[0]) + int(1)) + '.' + date[1] + '-' + str(int(date[0]) + int(2)) + '.' + date[1]
                    vsak_ploskireva_endo = str(int(date[0]) + int(2)) + '.' + date[1] + '-02.' + month + ' н/р'
                    endDate = '02.' + month + '.' + date[2]
                elif (date[0] == '28' and date[1] in ['01', '03', '05', '07', '08', '10', '12'] or date[0] == '27'
                      and date[1] in ['04', '06', '09', '11'] or date[0] == '25' and date[1] == '02'):
                    zpv = date[0] + '.' + date[1] + '-' + str(int(date[0]) + int(1)) + '.' + date[1]
                    selenite = str(int(date[0]) + int(1)) + '.' + date[1] + '-' + str(int(date[0]) + int(2)) + '.' + date[1]
                    vsak_ploskireva_endo = str(int(date[0]) + int(2)) + '.' + date[1] + '-01.' + month + ' н/р'
                    endDate = '01.' + month + '.' + date[2]
                else:
                    zpv = date[0] + '.' + date[1] + '-' + str(int(date[0]) + int(1)) + '.' + date[1]
                    selenite = str(int(date[0]) + int(1)) + '.' + date[1] + '-' + str(int(date[0]) + int(2)) + '.' + date[1]
                    vsak_ploskireva_endo = str(int(date[0]) + int(2)) + '.' + date[1] + '-' + str(int(date[0]) + int(4)) + '.' + date[1] + ' н/р'
                    endDate = str(int(date[0]) + int(4)) + '.' + date[1] + '.' + date[2]
                identification = '-'
                result = 'ПКФ, в том числе бактерии\n рода Salmonella  н/о'
                new_data = (zpv, selenite, vsak_ploskireva_endo, identification, endDate, result, feldsher, doctor, self.act)
                update_data_into_table_pkf_vb = f"""UPDATE pkf_vb_{year} SET ZPV = ?, selenite = ?, VSAK_Ploskireva_ENDO = ?, 
                identification = ?, endDate = ?, result = ?, feldsher = ?, doctor = ? where act = ?"""
                Database.cursor.execute(update_data_into_table_pkf_vb, new_data)
            else:
                showinfo('Ошибка', 'Такого номера акта отбора не существует')
            Database.db.commit()
        if type == 'listeria':
            if len(self.act) > 0:
                if (date[0] == '31' and date[1] in ['01', '03', '05', '07', '08', '10', '12'] or date[0] == '30'
                        and date[1] in ['04', '06', '09', '11'] or date[0] == '28' and date[1] == '02' or
                        date[0] == '29' and date[1] == '02'):
                    frazer_1 = date[0] + '.' + date[1] + '-01.' + month
                    palcam_1 = '01.' + month + '-' + '03.' + month + ' н/р'
                    aloe_1 = '01.' + month + '-' + '03.' + month + ' н/р'
                    frazer_2 = '01.' + month + '-' + '03.' + month
                    palcam_2 = '03.' + month + '-' + '05.' + month + ' н/р'
                    aloe_2 = '03.' + month + '-' + '05.' + month + ' н/р'
                    endDate = '05.' + month + '.' + date[2]
                elif (date[0] == '30' and date[1] in ['01', '03', '05', '07', '08', '10', '12'] or date[0] == '29'
                      and date[1] in ['04', '06', '09', '11']) or date[0] == '27' and date[1] == '02':
                    frazer_1 = date[0] + '.' + date[1] + '-' + str(int(date[0]) + int(1)) + '.' + date[1]
                    palcam_1 = str(int(date[0]) + int(1)) + '.' + date[1] + '-' + '02.' + month + ' н/р'
                    aloe_1 = str(int(date[0]) + int(1)) + '.' + date[1] + '-' + '02.' + month + ' н/р'
                    frazer_2 = str(int(date[0]) + int(1)) + '.' + date[1] + '-' + '02.' + month
                    palcam_2 = '02.' + month + '-' + '04.' + month + ' н/р'
                    aloe_2 = '04.' + month + '-' + '04.' + month + ' н/р'
                    endDate = '04.' + month + '.' + date[2]
                elif (date[0] == '29' and date[1] in ['01', '03', '05', '07', '08', '10', '12'] or date[0] == '28'
                      and date[1] in ['04', '06', '09', '11']) or date[0] == '26' and date[1] == '02':
                    frazer_1 = date[0] + '.' + date[1] + '-' + str(int(date[0]) + int(1)) + '.' + date[1]
                    palcam_1 = str(int(date[0]) + int(1)) + '.' + date[1] + '-' + '01.' + month + ' н/р'
                    aloe_1 = str(int(date[0]) + int(1)) + '.' + date[1] + '-' + '01.' + month + ' н/р'
                    frazer_2 = str(int(date[0]) + int(1)) + '.' + date[1] + '-' + '01.' + month
                    palcam_2 = '01.' + month + '-' + '03.' + month + ' н/р'
                    aloe_2 = '01.' + month + '-' + '03.' + month + ' н/р'
                    endDate = '03.' + month + '.' + date[2]
                elif (date[0] == '28' and date[1] in ['01', '03', '05', '07', '08', '10', '12'] or date[0] == '27'
                      and date[1] in ['04', '06', '09', '11']) or date[0] == '25' and date[1] == '02':
                    frazer_1 = date[0] + '.' + date[1] + '-' + str(int(date[0]) + int(1)) + '.' + date[1]
                    palcam_1 = str(int(date[0]) + int(1)) + '.' + date[1] + '-' + str(int(date[0]) + int(3)) + '.' + date[1] + ' н/р'
                    aloe_1 = str(int(date[0]) + int(1)) + '.' + date[1] + '-' + str(int(date[0]) + int(3)) + '.' + date[1] + ' н/р'
                    frazer_2 = str(int(date[0]) + int(1)) + '.' + date[1] + '-' + str(int(date[0]) + int(3)) + '.' + date[1]
                    palcam_2 = str(int(date[0]) + int(3)) + '.' + date[1] + '-' + '02.' + month + ' н/р'
                    aloe_2 = str(int(date[0]) + int(3)) + '.' + date[1] + '-' + '02.' + month + ' н/р'
                    endDate = '02.' + month + '.' + date[2]
                elif (date[0] == '27' and date[1] in ['01', '03', '05', '07', '08', '10', '12'] or date[0] == '26'
                      and date[1] in ['04', '06', '09', '11']) or date[0] == '24' and date[1] == '02':
                    frazer_1 = date[0] + '.' + date[1] + '-' + str(int(date[0]) + int(1)) + '.' + date[1]
                    palcam_1 = str(int(date[0]) + int(1)) + '.' + date[1] + '-' + str(int(date[0]) + int(3)) + '.' + date[1] + ' н/р'
                    aloe_1 = str(int(date[0]) + int(1)) + '.' + date[1] + '-' + str(int(date[0]) + int(3)) + '.' + date[1] + ' н/р'
                    frazer_2 = str(int(date[0]) + int(1)) + '.' + date[1] + '-' + str(int(date[0]) + int(3)) + '.' + date[1]
                    palcam_2 = str(int(date[0]) + int(3)) + '.' + date[1] + '-' + '01.' + month + ' н/р'
                    aloe_2 = str(int(date[0]) + int(3)) + '.' + date[1] + '-' + '01.' + month + ' н/р'
                    endDate = '01.' + month + '.' + date[2]
                else:
                    frazer_1 = date[0] + '.' + date[1] + '-' + str(int(date[0]) + int(1)) + '.' + date[1]
                    palcam_1 = str(int(date[0]) + int(1)) + '.' + date[1] + '-' + str(int(date[0]) + int(3)) + '.' + \
                               date[1] + ' н/р'
                    aloe_1 = str(int(date[0]) + int(1)) + '.' + date[1] + '-' + str(int(date[0]) + int(3)) + '.' + \
                               date[1] + ' н/р'
                    frazer_2 = str(int(date[0]) + int(1)) + '.' + date[1] + '-' + str(int(date[0]) + int(3)) + '.' + \
                               date[1]
                    palcam_2 = str(int(date[0]) + int(3)) + '.' + date[1] + '-' + str(int(date[0]) + int(5)) + '.' + \
                               date[1] + ' н/р'
                    aloe_2 = str(int(date[0]) + int(3)) + '.' + date[1] + '-' + str(int(date[0]) + int(5)) + '.' + \
                             date[1] + ' н/р'
                    endDate = str(int(date[0]) + int(5)) + '.' + date[1] + '.' + date[2]
                identification = '-'
                result = 'L. monocytogenes\nне обнаружена'
                new_data = (frazer_1, palcam_1, aloe_1, frazer_2, palcam_2, aloe_2, identification, endDate, result, feldsher, doctor, self.act)
                update_data_into_table_listeria_vb = f"""UPDATE Listeria_vb_{year} SET frazer_1 = ?, palcam_1 = ?, ALOE_1 = ?, 
                frazer_2 = ?, palcam_2 = ?, ALOE_2 = ?, identification = ?, endDate = ?, result = ?, feldsher = ?, 
                doctor = ? where act = ?"""
                Database.cursor.execute(update_data_into_table_listeria_vb, new_data)
            else:
                showinfo('Ошибка', 'Такого номера акта отбора не существует')
            Database.db.commit()
        if type == 'kmafanm':
            if len(self.act) > 0:
                accumulation_medium = date[0] + '.' + date[1]
                if (date[0] == '31' and date[1] in ['01', '03', '05', '07', '08', '10', '12'] or date[0] == '30'
                        and date[1] in ['04', '06', '09', '11'] or date[0] == '28' and date[1] == '02' or date[0] == '29' and date[1] == '02'):
                    mpa = date[0] + '.' + date[1] + '-03.' + month
                    endDate = '03.' + month + '.' + date[2]
                elif (date[0] == '30' and date[1] in ['01', '03', '05', '07', '08', '10', '12'] or date[0] == '29'
                        and date[1] in ['04', '06', '09', '11'] or date[0] == '27' and date[1] == '02'):
                    mpa = date[0] + '.' + date[1] + '-02.' + month
                    endDate = '02.' + month + '.' + date[2]
                elif (date[0] == '29' and date[1] in ['01', '03', '05', '07', '08', '10', '12'] or date[0] == '28'
                        and date[1] in ['04', '06', '09', '11'] or date[0] == '26' and date[1] == '02'):
                    mpa = date[0] + '.' + date[1] + '-01.' + month
                    endDate = '01.' + month + '.' + date[2]
                else:
                    mpa = date[0] + '.' + date[1] + '-' + str(int(date[0])+int(3)) + '.' + date[1]
                    endDate = str(int(date[0]) + int(3)) + '.' + date[1] + '.' + date[2]
                result = 'н/о'
                new_data = (accumulation_medium, mpa, endDate, result, feldsher, doctor, self.act)
                update_data_into_table_kmafanm_vb = f"""UPDATE kmafanm_vb_{year} SET accumulation_medium = ?, mpa = ?, 
                endDate = ?, result = ?, feldsher = ?, doctor = ? where act = ?"""
                Database.cursor.execute(update_data_into_table_kmafanm_vb, new_data)
            else:
                showinfo('Ошибка', 'Такого номера акта отбора не существует')
            Database.db.commit()
        if type == 'water':
            if len(self.act) > 0:
                start_of_testing = self.start_of_testing[:8].split('.')
                time = self.start_of_testing[-8:]
                OMCH_1 = 0
                OMCH_2 = 0
                OMCH_result = int((OMCH_1+OMCH_2)/2)
                OKB_1 = 'Н/о в 100см3'
                OKB_2 = 'Н/о в 100см3'
                OKB_3 = 'Н/о в 100см3'
                OKB_result = 'Н/о в 100см3'
                TKB_1 = 'Н/о в 100см3'
                TKB_2 = 'Н/о в 100см3'
                TKB_3 = 'Н/о в 100см3'
                TKB_result = 'Н/о в 100см3'
                if (start_of_testing[0] == '31' and start_of_testing[1] in ['01', '03', '05', '07', '08', '10', '12']
                        or start_of_testing[0] == '30' and start_of_testing[1] in ['04', '06', '09', '11'] or
                        start_of_testing[0] == '28' and start_of_testing[1] == '02' or start_of_testing[0] == '29'
                        and start_of_testing[1] == '02'):
                    endDate = '02.' + month + '.' + date[2] + time
                elif (start_of_testing[0] == '30' and start_of_testing[1] in ['01', '03', '05', '07', '08', '10', '12']
                      or start_of_testing[0] == '29' and start_of_testing[1] in ['04', '06', '09', '11'] or
                      start_of_testing[0] == '27' and start_of_testing[1] == '02'):
                    endDate = '01.' + month + '.' + date[2] + time
                else:
                    endDate = str(int(start_of_testing[0]) + int(2)) + '.' + start_of_testing[1] + '.' + date[2] + time
                new_data = (OMCH_1, OMCH_2, OMCH_result, OKB_1, OKB_2, OKB_3, OKB_result, TKB_1, TKB_2, TKB_3, TKB_result, endDate, feldsher, doctor, self.act)
                update_data_into_table_water_vb = f"""UPDATE water_vb_{year} SET OMCH_1 = ?, OMCH_2 = ?, OMCH_result = ?,
                 OKB_1 = ?, OKB_2 = ?, OKB_3 = ?, OKB_result = ?, TKB_1 = ?, TKB_2 = ?, TKB_3 = ?, TKB_result = ?, 
                 endDate = ?, feldsher = ?, doctor = ? where act = ?"""
                Database.cursor.execute(update_data_into_table_water_vb, new_data)
            else:
                showinfo('Ошибка', 'Такого номера акта отбора не существует')
            Database.db.commit()
        if type == 'mold_yeast':
            if len(self.act) > 0:
                broth_saburo = '-'
                if ((date[0] == '31' and date[1] in ['01', '03', '05', '07', '08', '10', '12'] or date[0] == '30'
                        and date[1] in ['04', '06', '09', '11'] or date[0] == '28' and date[1] == '02' or
                        date[0] == '29' and date[1] == '02')):
                    agar_saburo = date[0] + '.' + date[1] + '-05.' + month
                    endDate = '05.' + month + '.' + date[2]
                elif ((date[0] == '30' and date[1] in ['01', '03', '05', '07', '08', '10', '12'] or date[0] == '29'
                        and date[1] in ['04', '06', '09', '11'] or date[0] == '27' and date[1] == '02')):
                    agar_saburo = date[0] + '.' + date[1] + '-04.' + month
                    endDate = '04.' + month + '.' + date[2]
                elif ((date[0] == '29' and date[1] in ['01', '03', '05', '07', '08', '10', '12'] or date[0] == '28'
                        and date[1] in ['04', '06', '09', '11'] or date[0] == '26' and date[1] == '02')):
                    agar_saburo = date[0] + '.' + date[1] + '-03.' + month
                    endDate = '03.' + month + '.' + date[2]
                elif ((date[0] == '28' and date[1] in ['01', '03', '05', '07', '08', '10', '12'] or date[0] == '27'
                        and date[1] in ['04', '06', '09', '11'] or date[0] == '25' and date[1] == '02')):
                    agar_saburo = date[0] + '.' + date[1] + '-02.' + month
                    endDate = '02.' + month + '.' + date[2]
                elif ((date[0] == '27' and date[1] in ['01', '03', '05', '07', '08', '10', '12'] or date[0] == '26'
                        and date[1] in ['04', '06', '09', '11'] or date[0] == '24' and date[1] == '02')):
                    agar_saburo = date[0] + '.' + date[1] + '-01.' + month
                    endDate = '01.' + month + '.' + date[2]
                else:
                    agar_saburo = date[0] + '.' + date[1] + '-' + str(int(date[0])+int(5)) + '.' + date[1]
                    endDate = str(int(date[0]) + int(5)) + '.' + date[1] + '.' + date[2]
                identification = '-'
                result = 'н/о'
                new_data = (broth_saburo, agar_saburo, identification, endDate, result, feldsher, doctor, self.act)
                update_data_into_table_mold_yeast_vb = f"""UPDATE mold_yeast_vb_{year} SET broth_saburo = ?, agar_saburo = ?, identification = ?, 
                endDate = ?, result = ?, feldsher = ?, doctor = ? where act = ?"""
                Database.cursor.execute(update_data_into_table_mold_yeast_vb, new_data)
            else:
                showinfo('Ошибка', 'Такого номера акта отбора не существует')
            Database.db.commit()
        if type == 'staphylococcus':
            if len(self.act) > 0:
                if (date[0] == '31' and date[1] in ['01', '03', '05', '07', '08', '10', '12'] or date[0] == '30'
                        and date[1] in ['04', '06', '09', '11'] or date[0] == '28' and date[1] == '02' or date[0] == '29' and date[1] == '02'):
                    salt_broth = date[0] + '.' + date[1] + '-01.' + month
                    gsa = '01.' + month + '-03.' + month
                    endDate = '03.' + month + '.' + date[2]
                elif (date[0] == '30' and date[1] in ['01', '03', '05', '07', '08', '10', '12'] or date[0] == '29'
                        and date[1] in ['04', '06', '09', '11'] or date[0] == '27' and date[1] == '02'):
                    salt_broth = date[0] + '.' + date[1] + '-' + str(int(date[0])+int(1)) + '.' + date[1]
                    gsa = str(int(date[0])+int(1)) + '.' + date[1] + '-02.' + month
                    endDate = '02.' + month + '.' + date[2]
                elif (date[0] == '29' and date[1] in ['01', '03', '05', '07', '08', '10', '12'] or date[0] == '28'
                        and date[1] in ['04', '06', '09', '11'] or date[0] == '26' and date[1] == '02'):
                    salt_broth = date[0] + '.' + date[1] + '-' + str(int(date[0])+int(1)) + '.' + date[1]
                    gsa = str(int(date[0]) + int(1)) + '.' + date[1] + '-01.' + month
                    endDate = '02.' + month + '.' + date[2]
                else:
                    salt_broth = date[0] + '.' + date[1] + '-' + str(int(date[0])+int(1)) + '.' + date[1]
                    gsa = str(int(date[0]) + int(1)) + '.' + date[1] + '-' + str(int(date[0]) + int(3)) + '.' + date[1]
                    endDate = str(int(date[0]) + int(3)) + '.' + date[1] + '.' + date[2]
                plasma_mannitol = '-'
                result = 'St.aureus н/о'
                new_data = (salt_broth, gsa, plasma_mannitol, endDate, result, feldsher, doctor, self.act)
                update_data_into_table_staphylococcus_vb = f"""UPDATE staphylococcus_vb_{year} SET salt_broth = ?, 
                gsa = ?, plasma_mannitol = ?, endDate = ?, result = ?, feldsher = ?, doctor = ? where act = ?"""
                Database.cursor.execute(update_data_into_table_staphylococcus_vb, new_data)
            else:
                showinfo('Ошибка', 'Такого номера акта отбора не существует')
            Database.db.commit()
        self.search_table_vb(type, year)

    def create_changes_water_vb(self, sample_number: tk.Entry, omch_1: tk.Entry, omch_2: tk.Entry, okb_1: tk.Entry,
                                okb_2: tk.Entry, okb_3: tk.Entry, okb_result: tk.Entry, tkb_1: tk.Entry, tkb_2: tk.Entry,
                                tkb_3: tk.Entry, tkb_result: tk.Entry, endDate: tk.Entry, year):
        sample_number = int(sample_number.get())
        omch_1 = int(omch_1.get())
        omch_2 = int(omch_2.get())
        omch_result = int((omch_1+omch_2)/2)
        okb_1 = str(okb_1.get())
        okb_2 = str(okb_2.get())
        okb_3 = str(okb_3.get())
        okb_result = str(okb_result.get())
        tkb_1 = str(tkb_1.get())
        tkb_2 = str(tkb_2.get())
        tkb_3 = str(tkb_3.get())
        tkb_result = str(tkb_result.get())
        endDate = str(endDate.get())
        new_data = (omch_1, omch_2, omch_result, okb_1, okb_2, okb_3, okb_result, tkb_1, tkb_2, tkb_3, tkb_result,
                    endDate, sample_number)
        update_data_into_table_water_vb = f"""UPDATE water_vb_{year} SET OMCH_1 = ?, OMCH_2 = ?, OMCH_result = ?,
                 OKB_1 = ?, OKB_2 = ?, OKB_3 = ?, OKB_result = ?, TKB_1 = ?, TKB_2 = ?, TKB_3 = ?, TKB_result = ?, 
                 endDate = ? where id = ?"""
        Database.cursor.execute(update_data_into_table_water_vb, new_data)
        Database.db.commit()
        self.search_table_vb('water', year)
    def create_changes_bgkp_vb(self, sample_number: tk.Entry, koda_kessler: tk.Entry, endo: tk.Entry,
                       identification: tk.Entry, endDate: tk.Entry, result: tk.Entry, year):
        result = str(result.get())
        sample_number = int(sample_number.get())
        koda_kessler = str(koda_kessler.get())
        endo = str(endo.get())
        identification = str(identification.get())
        endDate = str(endDate.get())
        new_data = (koda_kessler, endo, identification, endDate, result, sample_number)
        update_data_into_table_bgkp_vb = f"""UPDATE bgkp_vb_{year} SET KODA_Kessler = ?, ENDO = ?, identification = ?, 
        endDate = ?, result = ? where id = ?"""
        Database.cursor.execute(update_data_into_table_bgkp_vb, new_data)
        Database.db.commit()
        self.search_table_vb('bgkp', year)

    def create_changes_pkf_vb(self, sample_number: tk.Entry, zpv: tk.Entry, selenite: tk.Entry, vsak_ploskireva_endo: tk.Entry,
                       identification: tk.Entry, endDate: tk.Entry, result: tk.Entry, year):
        result = str(result.get())
        sample_number = int(sample_number.get())
        zpv = str(zpv.get())
        selenite = str(selenite.get())
        vsak_ploskireva_endo = str(vsak_ploskireva_endo.get())
        identification = str(identification.get())
        endDate = str(endDate.get())
        new_data = (zpv, selenite, vsak_ploskireva_endo, identification, endDate, result, sample_number)
        update_data_into_table_pkf_vb = f"""UPDATE pkf_vb_{year} SET ZPV = ?, selenite = ?, VSAK_Ploskireva_ENDO = ?, identification = ?, 
        endDate = ?, result = ? where id = ?"""
        Database.cursor.execute(update_data_into_table_pkf_vb, new_data)
        Database.db.commit()
        self.search_table_vb('pkf', year)

    def create_changes_listeria_vb(self, sample_number: tk.Entry, frazer_1: tk.Entry, palcam_1: tk.Entry, aloe_1: tk.Entry,
                                   frazer_2: tk.Entry, palcam_2: tk.Entry, aloe_2: tk.Entry, identification: tk.Entry,
                                   endDate: tk.Entry, result: tk.Entry, year):
        result = str(result.get())
        sample_number = int(sample_number.get())
        frazer_1 = str(frazer_1.get())
        palcam_1 = str(palcam_1.get())
        aloe_1 = str(aloe_1.get())
        frazer_2 = str(frazer_2.get())
        palcam_2 = str(palcam_2.get())
        aloe_2 = str(aloe_2.get())
        identification = str(identification.get())
        endDate = str(endDate.get())
        new_data = (frazer_1, palcam_1, aloe_1, frazer_2, palcam_2, aloe_2, identification, endDate, result, sample_number)
        update_data_into_table_listeria_vb = f"""UPDATE listeria_vb_{year} SET frazer_1 = ?, palcam_1 = ?, ALOE_1 = ?, frazer_2 = ?, 
        palcam_2 = ?, ALOE_2 = ?, identification = ?, endDate = ?, result = ? where id = ?"""
        Database.cursor.execute(update_data_into_table_listeria_vb, new_data)
        Database.db.commit()
        self.search_table_vb('listeria', year)

    def create_changes_kmafanm_vb(self, sample_number: tk.Entry, accumulation_medium: tk.Entry, mpa: tk.Entry,
                                  endDate: tk.Entry, result: tk.Entry, year):
        result = str(result.get())
        sample_number = int(sample_number.get())
        accumulation_medium = str(accumulation_medium.get())
        mpa = str(mpa.get())
        endDate = str(endDate.get())
        new_data = (accumulation_medium, mpa, endDate, result, sample_number)
        update_data_into_table_kmafanm_vb = f"""UPDATE kmafanm_vb_{year} SET accumulation_medium = ?, mpa = ?, 
        endDate = ?, result = ? where id = ?"""
        Database.cursor.execute(update_data_into_table_kmafanm_vb, new_data)
        Database.db.commit()
        self.search_table_vb('kmafanm', year)

    def create_changes_mold_yeast_vb(self, sample_number: tk.Entry, broth_saburo: tk.Entry, agar_saburo: tk.Entry,
                       identification: tk.Entry, endDate: tk.Entry, result: tk.Entry, year):
        result = str(result.get())
        sample_number = int(sample_number.get())
        broth_saburo = str(broth_saburo.get())
        agar_saburo = str(agar_saburo.get())
        identification = str(identification.get())
        endDate = str(endDate.get())
        new_data = (broth_saburo, agar_saburo, identification, endDate, result, sample_number)
        update_data_into_table_mold_yeast_vb = f"""UPDATE mold_yeast_vb_{year} SET broth_saburo = ?, agar_saburo = ?, 
        identification = ?, endDate = ?, result = ? where id = ?"""
        Database.cursor.execute(update_data_into_table_mold_yeast_vb, new_data)
        Database.db.commit()
        self.search_table_vb('mold_yeast', year)

    def create_changes_staphylococcus_vb(self, sample_number: tk.Entry, salt_broth: tk.Entry, gsa: tk.Entry,
                       plasma_mannitol: tk.Entry, endDate: tk.Entry, result: tk.Entry, year):
        result = str(result.get())
        sample_number = int(sample_number.get())
        salt_broth = str(salt_broth.get())
        gsa = str(gsa.get())
        plasma_mannitol = str(plasma_mannitol.get())
        endDate = str(endDate.get())
        new_data = (salt_broth, gsa, plasma_mannitol, endDate, result, sample_number)
        update_data_into_table_staphylococcus_vb = f"""UPDATE staphylococcus_vb_{year} SET salt_broth = ?, GSA = ?, 
        plasma_mannitol = ?, endDate = ?, result = ? where id = ?"""
        Database.cursor.execute(update_data_into_table_staphylococcus_vb, new_data)
        Database.db.commit()
        self.search_table_vb('staphylococcus', year)

    def get_users(self):
        select_feldshers = f"""SELECT user FROM users WHERE post LIKE ?"""
        Database.cursor.execute(select_feldshers, ('фельдшер-лаборант',))
        feldshers = Database.cursor.fetchall()
        for feldsher in feldshers:
            self.feldshers.append(''.join(feldsher))
        select_doctors = f"""SELECT user FROM users WHERE post LIKE ?"""
        Database.cursor.execute(select_doctors, ('врач-лаборант',))
        doctors = Database.cursor.fetchall()
        for doctor in doctors:
            self.doctors.append(''.join(doctor))
        select_inspector = f"""SELECT user FROM users WHERE post LIKE ?"""
        Database.cursor.execute(select_inspector, ('%зав. лаб. отдела%',))
        inspectors = Database.cursor.fetchall()
        for inspector in inspectors:
            self.inspectors.append(''.join(inspector))

    def search_table_vb(self, type, year):
        [child.destroy() for child in self.win.winfo_children()]
        self.create_menubar()
        top_frame = tk.Frame(self.win, bg='grey')
        bottom_frame = tk.Frame(self.win)
        top_frame.grid(row=0, column=0, sticky="news")
        bottom_frame.grid(row=1, column=0, sticky="news")
        MAINPAGE.style.theme_use("clam")
        MAINPAGE.style.configure('Treeview', background='grey', foreground='white', fieldbackground='grey',
                                 rowheight=30, sticky='nsew')
        if type == 'water':
            self.get_data_into_table_water_vb(year)
            heads = ['№', 'Идентификационный номер', 'Дата и время начала испытаний', 'Наименование пробы, место взятия пробы',
                     'ОМЧ 1', 'ОМЧ 2', 'ОМЧ результат', 'ОКБ 1', 'ОКБ 2', 'ОКБ 3', 'ОКБ результат', 'ТКБ 1', 'ТКБ 2',
                     'ТКБ 3', 'ТКБ результат', 'Дата и время окончания исследований']
        elif type == 'mold_yeast':
            self.get_data_into_table_mold_yeast_vb(year)
            heads = ['№', 'Идентификационный номер', 'Место взятия смыва', 'Бульон Сабуро', 'Агар Сабуро', 'Идентификация',
                     'Дата окончания исследований', 'Результат испытаний']
        elif type == 'bgkp':
            self.get_data_into_table_bgkp_vb(year)
            heads = ['№', 'Идентификационный номер', 'Место взятия смыва', 'Среда КОДА; Среда Кесслер (рыбные предприятия)',
                     'Среда ЭНДО', 'Идентификация', 'Дата окончания исследований', 'Результат испытаний']
        elif type == 'pkf':
            self.get_data_into_table_pkf_vb(year)
            heads = ['№', 'Идентификационный номер', 'Место взятия смыва', 'Забуференная пептонная вода', 'Селенит',
                     'Среды ВСАК, Плоскирева, Эндо', 'Идентификация', 'Дата окончания исследований',
                     'Результат испытаний']
        elif type == 'listeria':
            self.get_data_into_table_listeria_vb(year)
            heads = ['№ п/п', 'Идентификационный номер', 'Место взятия смыва', 'Среда Фрейзера 1', 'Среда Палкам 1',
                     'Среда АЛОЭ 1', 'Среда Фрейзера 2', 'Среда Палкам 2', 'Среда АЛОЭ 2', 'Идентификация',
                     'Дата окончания исследований', 'Результат испытаний']
        elif type == 'kmafanm':
            self.get_data_into_table_kmafanm_vb(year)
            heads = ['№ п/п', 'Идентификационный номер', 'Место взятия смыва', 'Среда накопления', 'МПА',
                     'Дата окончания исследований', 'Результат испытаний']
        elif type == 'staphylococcus':
            self.get_data_into_table_staphylococcus_vb(year)
            heads = ['№ п/п', 'Идентификационный номер', 'Место взятия смыва', 'Солевой бульон', 'ЖСА', 'Плазма/манит',
                     'Дата окончания исследований', 'Результат испытаний']
        table = ttk.Treeview(top_frame, show='headings', columns=heads)
        for header in heads:
            table.heading(header, text=header, anchor='s')
            table.column(header, width=100, minwidth=40, anchor='center')
        for row in self.samples:
            if type == 'water':
                table.insert('', tk.END, values=[row[0], row[1], row[5], row[2] + ', ' + row[4], row[9], row[10], row[11],
                                             row[12], row[13], row[14], row[15], row[16], row[17], row[18], row[19], row[8]])
                self.start_of_testing = row[5]
            elif type == 'mold_yeast':
                table.insert('', tk.END, values=[row[0], row[1], row[2], row[10], row[11], row[5], row[8], row[9]])
            elif type == 'bgkp' or type == 'staphylococcus':
                table.insert('', tk.END, values=[row[0], row[1], row[2], row[10], row[11], row[12], row[8], row[9]])
            elif type == 'pkf':
                table.insert('', tk.END, values=[row[0], row[1], row[2], row[10], row[11], row[12], row[13], row[8], row[9]])
            elif type == 'listeria':
                table.insert('', tk.END,
                             values=[row[0], row[1], row[2], row[10], row[11], row[12], row[13], row[14], row[15],
                                     row[16], row[8], row[9]])
            elif type == 'kmafanm':
                table.insert('', tk.END, values=[row[0], row[1], row[2], row[10], row[11], row[8], row[9]])
        scroll_pane = ttk.Scrollbar(top_frame, command=table.yview)
        table.configure(yscrollcommand=scroll_pane.set)
        scroll_pane.pack(side=tk.RIGHT, fill=tk.BOTH)
        table.pack(expand=tk.YES, fill=tk.BOTH)
        self.samples = []
        tk.Label(bottom_frame, text='Номер пробы:', font='16').grid(row=0, column=0, pady=2)
        sample_number = tk.Entry(bottom_frame, font='16', width=30)
        sample_number.grid(row=0, column=1, pady=2)
        if type == 'water':
            tk.Label(bottom_frame, text='ОМЧ 1:', font='16').grid(row=1, column=0, pady=2)
            omch_1 = tk.Entry(bottom_frame, font='16', width=30)
            omch_1.insert(0, '0')
            omch_1.grid(row=1, column=1, pady=2)
            tk.Label(bottom_frame, text='ОМЧ 2:', font='16').grid(row=2, column=0, pady=2)
            omch_2 = tk.Entry(bottom_frame, font='16', width=30)
            omch_2.insert(0, '0')
            omch_2.grid(row=2, column=1, pady=2)
            tk.Label(bottom_frame, text='ОКБ 1:', font='16').grid(row=3, column=0, pady=2)
            okb_1 = tk.Entry(bottom_frame, font='16', width=30)
            okb_1.insert(0, 'Н/о в 100см3')
            okb_1.grid(row=3, column=1, pady=2)
            tk.Label(bottom_frame, text='ОКБ 2:', font='16').grid(row=4, column=0, pady=2)
            okb_2 = tk.Entry(bottom_frame, font='16', width=30)
            okb_2.insert(0, 'Н/о в 100см3')
            okb_2.grid(row=4, column=1, pady=2)
            tk.Label(bottom_frame, text='ОКБ 3:', font='16').grid(row=5, column=0, pady=2)
            okb_3 = tk.Entry(bottom_frame, font='16', width=30)
            okb_3.insert(0, 'Н/о в 100см3')
            okb_3.grid(row=5, column=1, pady=2)
            tk.Label(bottom_frame, text='ОКБ результат:', font='16').grid(row=6, column=0, pady=2)
            okb_result = tk.Entry(bottom_frame, font='16', width=30)
            okb_result.insert(0, 'Н/о в 100см3')
            okb_result.grid(row=6, column=1, pady=2)
            tk.Label(bottom_frame, text='ТКБ 1:', font='16').grid(row=7, column=0, pady=2)
            tkb_1 = tk.Entry(bottom_frame, font='16', width=30)
            tkb_1.insert(0, 'Н/о в 100см3')
            tkb_1.grid(row=7, column=1, pady=2)
            tk.Label(bottom_frame, text='ТКБ 2:', font='16').grid(row=8, column=0, pady=2)
            tkb_2 = tk.Entry(bottom_frame, font='16', width=30)
            tkb_2.insert(0, 'Н/о в 100см3')
            tkb_2.grid(row=8, column=1, pady=2)
            tk.Label(bottom_frame, text='ТКБ 3:', font='16').grid(row=9, column=0, pady=2)
            tkb_3 = tk.Entry(bottom_frame, font='16', width=30)
            tkb_3.insert(0, 'Н/о в 100см3')
            tkb_3.grid(row=9, column=1, pady=2)
            tk.Label(bottom_frame, text='ТКБ результат:', font='16').grid(row=10, column=0, pady=2)
            tkb_result = tk.Entry(bottom_frame, font='16', width=30)
            tkb_result.insert(0, 'Н/о в 100см3')
            tkb_result.grid(row=10, column=1, pady=2)
            tk.Label(bottom_frame, text='Дата и время\n окончания исследований:', font='16').grid(row=11, column=0, pady=2)
            endDate = tk.Entry(bottom_frame, font='16', width=30)
            endDate.grid(row=11, column=1, pady=2)
            btn_insert_one = tk.Button(bottom_frame, text='Ввести данные', font='16',
                                       command=lambda: self.create_changes_water_vb(sample_number, omch_1, omch_2, okb_1,
                                                                                   okb_2, okb_3, okb_result, tkb_1, tkb_2,
                                                                                   tkb_3, tkb_result, endDate, year))
            btn_insert_one.grid(row=12, column=1)
        elif type == 'mold_yeast':
            tk.Label(bottom_frame, text='Бульон Сабуро:', font='20').grid(row=1, column=0, pady=30)
            broth_saburo = tk.Entry(bottom_frame, font='20', width=30)
            broth_saburo.grid(row=1, column=1, pady=10)
            tk.Label(bottom_frame, text='Агар Сабуро:', font='20').grid(row=2, column=0, pady=10)
            agar_saburo = tk.Entry(bottom_frame, font='20', width=30)
            agar_saburo.grid(row=2, column=1, pady=10)
            tk.Label(bottom_frame, text='Идентификация:', font='20').grid(row=3, column=0, pady=10)
            identification = tk.Entry(bottom_frame, font='20', width=30)
            identification.grid(row=3, column=1, pady=10)
            tk.Label(bottom_frame, text='Дата окончания исследований:', font='20').grid(row=4, column=0, pady=10)
            endDate = tk.Entry(bottom_frame, font='20', width=30)
            endDate.grid(row=4, column=1, pady=10)
            tk.Label(bottom_frame, text='Результат испытаний:', font='20').grid(row=5, column=0, pady=10)
            result = tk.Entry(bottom_frame, font='20', width=30)
            result.grid(row=5, column=1, pady=10)
            btn_insert_one = tk.Button(bottom_frame, text='Ввести данные', font='20',
                                       command=lambda: self.create_changes_mold_yeast_vb(sample_number, broth_saburo,
                                                                                         agar_saburo, identification,
                                                                                         endDate, result,
                                                                                         year))
            btn_insert_one.grid(row=6, column=1)
        elif type == 'bgkp':
            tk.Label(bottom_frame, text='Среда КОДА; Среда Кесслер (рыбные предприятия):', font='20').grid(row=1,
                                                                                                           column=0,
                                                                                                           pady=30)
            koda_kessler = tk.Entry(bottom_frame, font='20', width=30)
            koda_kessler.grid(row=1, column=1, pady=10)
            tk.Label(bottom_frame, text='Среда ЭНДО:', font='20').grid(row=2, column=0, pady=10)
            endo = tk.Entry(bottom_frame, font='20', width=30)
            endo.grid(row=2, column=1, pady=10)
            tk.Label(bottom_frame, text='Идентификация:', font='20').grid(row=3, column=0, pady=10)
            identification = tk.Entry(bottom_frame, font='20', width=30)
            identification.grid(row=3, column=1, pady=10)
            tk.Label(bottom_frame, text='Дата окончания исследований:', font='20').grid(row=4, column=0, pady=10)
            endDate = tk.Entry(bottom_frame, font='20', width=30)
            endDate.grid(row=4, column=1, pady=10)
            tk.Label(bottom_frame, text='Результат испытаний:', font='20').grid(row=5, column=0, pady=10)
            result = tk.Entry(bottom_frame, font='20', width=30)
            result.grid(row=5, column=1, pady=10)
            btn_insert_one = tk.Button(bottom_frame, text='Ввести данные', font='20',
                                       command=lambda: self.create_changes_bgkp_vb(sample_number, koda_kessler,
                                                                                   endo, identification, endDate,
                                                                                   result, year))
            btn_insert_one.grid(row=6, column=1)
        elif type == 'pkf':
            tk.Label(bottom_frame, text='Забуференная пептонная вода:', font='20').grid(row=1, column=0, pady=30)
            zpv = tk.Entry(bottom_frame, font='20', width=30)
            zpv.grid(row=1, column=1, pady=10)
            tk.Label(bottom_frame, text='Селенит:', font='20').grid(row=2, column=0, pady=10)
            selenite = tk.Entry(bottom_frame, font='20', width=30)
            selenite.grid(row=2, column=1, pady=10)
            tk.Label(bottom_frame, text='Среды ВСАК, Плоскирева, Эндо:', font='20').grid(row=3, column=0, pady=10)
            vsak_ploskireva_endo = tk.Entry(bottom_frame, font='20', width=30)
            vsak_ploskireva_endo.grid(row=2, column=1, pady=10)
            tk.Label(bottom_frame, text='Идентификация:', font='20').grid(row=4, column=0, pady=10)
            identification = tk.Entry(bottom_frame, font='20', width=30)
            identification.grid(row=3, column=1, pady=10)
            tk.Label(bottom_frame, text='Дата окончания исследований:', font='20').grid(row=5, column=0, pady=10)
            endDate = tk.Entry(bottom_frame, font='20', width=30)
            endDate.grid(row=5, column=1, pady=10)
            tk.Label(bottom_frame, text='Результат испытаний:', font='20').grid(row=6, column=0, pady=10)
            result = tk.Entry(bottom_frame, font='20', width=30)
            result.grid(row=6, column=1, pady=10)
            btn_insert_one = tk.Button(bottom_frame, text='Ввести данные', font='20',
                                       command=lambda: self.create_changes_pkf_vb(sample_number, zpv, selenite,
                                                                                  vsak_ploskireva_endo, identification,
                                                                                  endDate,
                                                                                  result, year))
            btn_insert_one.grid(row=7, column=1)
        elif type == 'listeria':
            tk.Label(bottom_frame, text='Фрейзер 1:', font='15').grid(row=1, column=0, pady=3)
            frazer_1 = tk.Entry(bottom_frame, font='15', width=30)
            frazer_1.grid(row=1, column=1, pady=3)
            tk.Label(bottom_frame, text='Палкам 1:', font='15').grid(row=2, column=0, pady=3)
            palcam_1 = tk.Entry(bottom_frame, font='15', width=30)
            palcam_1.grid(row=2, column=1, pady=3)
            tk.Label(bottom_frame, text='АЛОЭ 1:', font='15').grid(row=3, column=0, pady=3)
            aloe_1 = tk.Entry(bottom_frame, font='15', width=30)
            aloe_1.grid(row=3, column=1, pady=3)
            tk.Label(bottom_frame, text='Фрейзер 2:', font='15').grid(row=4, column=0, pady=3)
            frazer_2 = tk.Entry(bottom_frame, font='15', width=30)
            frazer_2.grid(row=4, column=1, pady=3)
            tk.Label(bottom_frame, text='Палкам 2:', font='15').grid(row=5, column=0, pady=3)
            palcam_2 = tk.Entry(bottom_frame, font='15', width=30)
            palcam_2.grid(row=5, column=1, pady=3)
            tk.Label(bottom_frame, text='АЛОЭ 2:', font='15').grid(row=6, column=0, pady=3)
            aloe_2 = tk.Entry(bottom_frame, font='15', width=30)
            aloe_2.grid(row=6, column=1, pady=3)
            tk.Label(bottom_frame, text='Идентификация:', font='15').grid(row=7, column=0, pady=3)
            identification = tk.Entry(bottom_frame, font='15', width=30)
            identification.grid(row=7, column=1, pady=3)
            tk.Label(bottom_frame, text='Дата окончания исследований:', font='15').grid(row=8, column=0, pady=3)
            endDate = tk.Entry(bottom_frame, font='15', width=30)
            endDate.grid(row=8, column=1, pady=3)
            tk.Label(bottom_frame, text='Результат испытаний:', font='15').grid(row=9, column=0, pady=3)
            result = tk.Entry(bottom_frame, font='15', width=30)
            result.grid(row=9, column=1, pady=3)
            btn_insert_one = tk.Button(bottom_frame, text='Ввести данные', font='20',
                                       command=lambda: self.create_changes_listeria_vb(sample_number, frazer_1,
                                                                                       palcam_1,
                                                                                       aloe_1, frazer_2, palcam_2,
                                                                                       aloe_2,
                                                                                       identification, endDate, result,
                                                                                       year))
            btn_insert_one.grid(row=10, column=1)
        elif type == 'kmafanm':
            tk.Label(bottom_frame, text='Среда накопления:', font='15').grid(row=1, column=0, pady=3)
            accumulation_medium = tk.Entry(bottom_frame, font='15', width=30)
            accumulation_medium.grid(row=1, column=1, pady=3)
            tk.Label(bottom_frame, text='МПА:', font='15').grid(row=2, column=0, pady=3)
            mpa = tk.Entry(bottom_frame, font='15', width=30)
            mpa.grid(row=2, column=1, pady=3)
            tk.Label(bottom_frame, text='Дата окончания исследований:', font='15').grid(row=3, column=0, pady=3)
            endDate = tk.Entry(bottom_frame, font='15', width=30)
            endDate.grid(row=3, column=1, pady=3)
            tk.Label(bottom_frame, text='Результат испытаний:', font='15').grid(row=4, column=0, pady=3)
            result = tk.Entry(bottom_frame, font='15', width=30)
            result.grid(row=4, column=1, pady=3)
            btn_insert_one = tk.Button(bottom_frame, text='Ввести данные', font='20',
                                       command=lambda: self.create_changes_kmafanm_vb(sample_number,
                                                                                      accumulation_medium,
                                                                                      mpa, endDate, result, year))
            btn_insert_one.grid(row=5, column=1)
        elif type == 'staphylococcus':
            tk.Label(bottom_frame, text='Солевой бульон:', font='15').grid(row=1, column=0, pady=3)
            salt_broth = tk.Entry(bottom_frame, font='15', width=30)
            salt_broth.grid(row=1, column=1, pady=3)
            tk.Label(bottom_frame, text='ЖСА:', font='15').grid(row=2, column=0, pady=3)
            gsa = tk.Entry(bottom_frame, font='15', width=30)
            gsa.grid(row=2, column=1, pady=3)
            tk.Label(bottom_frame, text='Плазма/манит:', font='15').grid(row=3, column=0, pady=3)
            plasma_mannitol = tk.Entry(bottom_frame, font='15', width=30)
            plasma_mannitol.grid(row=3, column=1, pady=3)
            tk.Label(bottom_frame, text='Дата окончания исследований:', font='15').grid(row=4, column=0, pady=3)
            endDate = tk.Entry(bottom_frame, font='15', width=30)
            endDate.grid(row=4, column=1, pady=3)
            tk.Label(bottom_frame, text='Результат испытаний:', font='15').grid(row=5, column=0, pady=3)
            result = tk.Entry(bottom_frame, font='15', width=30)
            result.grid(row=5, column=1, pady=3)
            btn_insert_one = tk.Button(bottom_frame, text='Ввести данные', font='20',
                                       command=lambda: self.create_changes_staphylococcus_vb(sample_number, salt_broth,
                                                                                             gsa, plasma_mannitol,
                                                                                             endDate,
                                                                                             result, year))
            btn_insert_one.grid(row=6, column=1)
        btn_insert_all = tk.Button(bottom_frame, text='Заполнить все', font='16',
                                   command=lambda: self.update_data_into_table_vb(type, feldsher, doctor, year))
        btn_insert_all.grid(row=0, column=2, padx=100, pady=2)
        tk.Label(bottom_frame, text='Исполнители:', font='16').grid(row=1, column=2)
        tk.Label(bottom_frame, text='Фельдшер-лаборант:', font='20').grid(row=2, column=2)
        combobox_feldsher = ttk.Combobox(bottom_frame, font=f'Arial {int(MAINPAGE.screen_height / 64)}', state="readonly")
        combobox_feldsher['values'] = self.feldshers
        combobox_feldsher.grid(row=2, column=4, pady=f'{int(MAINPAGE.screen_height / 72)}')
        combobox_feldsher.current(0)
        get_feldsher = StringVar(value=combobox_feldsher.get())
        def selected_feldsher(event):
            get_feldsher = StringVar(value=combobox_feldsher.get())
            feldsher['text'] = get_feldsher
        combobox_feldsher.bind("<<ComboboxSelected>>", selected_feldsher)
        feldsher = tk.Entry(bottom_frame, textvariable=get_feldsher)
        tk.Label(bottom_frame, text='Врач-лаборант:', font='16').grid(row=3, column=2)
        combobox_doctor = ttk.Combobox(bottom_frame, font=f'Arial {int(MAINPAGE.screen_height / 64)}', state="readonly")
        combobox_doctor['values'] = self.doctors
        combobox_doctor.grid(row=3, column=4, pady=f'{int(MAINPAGE.screen_height / 72)}')
        combobox_doctor.current(0)
        get_doctor = StringVar(value=combobox_doctor.get())
        def selected_doctor(event):
            get_doctor = StringVar(value=combobox_doctor.get())
            doctor['text'] = get_doctor
        combobox_doctor.bind("<<ComboboxSelected>>", selected_doctor)
        doctor = tk.Entry(bottom_frame, textvariable=get_doctor)

    # Exel-журнал

    def request_exel_work_log(self):
        [child.destroy() for child in self.win.winfo_children()]
        self.create_menubar()
        win_search = tk.Toplevel(MAINPAGE.win)
        win_search.wm_title('Поиск проб')
        win_search.geometry("400x200+50+200")
        tk.Label(win_search, text='Год:', font='20').grid(row=0, column=0)
        year = tk.Entry(win_search, font='20', width=15)
        year.grid(row=0, column=1, padx=5, pady=20)
        btn = tk.Button(win_search, text='Сформировать', font='20', command=lambda: self.create_exel_work_log(year))
        btn.grid(row=1, column=1)

    def create_exel_work_log(self, year: tk.Entry):
        year = str(year.get())
        wb = Workbook()
        ws1 = wb.create_sheet("БГКП", 0)
        ws1.page_setup.orientation = ws1.ORIENTATION_LANDSCAPE
        ws1.page_margins = PageMargins(left=1/2.54, right=1/2.54, top=2/2.54, bottom=2/2.54)
        ws1.oddHeader.left.text = "17-92  РЖ Микробиологические исследования смывов"
        ws1.row_dimensions[1].height = 30
        ws1.row_dimensions[2].height = 90
        ws1.column_dimensions['A'].width = 8
        ws1.column_dimensions['B'].width = 6
        ws1.column_dimensions['C'].width = 6
        ws1.column_dimensions['D'].width = 40
        ws1.column_dimensions['E'].width = 8
        ws1.column_dimensions['F'].width = 8
        ws1.column_dimensions['G'].width = 8
        ws1.column_dimensions['H'].width = 8
        ws1.column_dimensions['I'].width = 18
        ws1.column_dimensions['J'].width = 20
        ws1.print_title_rows = '1:3'
        ws1.print_title_cols = 'A:K'
        ws1.merge_cells('A1:A2')
        ws1['A1'] = 'Дата поступления'
        ws1['A1'].alignment = Alignment(horizontal="center", vertical="center", text_rotation=90)
        ws1['A1'].font = Font(name='Times New Roman', size=9)
        ws1.merge_cells('B1:B2')
        ws1['B1'] = '№ акта'
        ws1['B1'].alignment = Alignment(horizontal="center", vertical="center")
        ws1['B1'].font = Font(name='Times New Roman', size=9)
        ws1.merge_cells('C1:C2')
        ws1['C1'] = '№ п/п'
        ws1['C1'].alignment = Alignment(horizontal="center", vertical="center")
        ws1['C1'].font = Font(name='Times New Roman', size=9)
        ws1.merge_cells('D1:D2')
        ws1['D1'] = 'Место взятия смыва'
        ws1['D1'].alignment = Alignment(horizontal="center", vertical="center")
        ws1['D1'].font = Font(name='Times New Roman', size=9)
        ws1.merge_cells('E1:G1')
        ws1['E1'] = 'Исследование на БГКП'
        ws1['E1'].alignment = Alignment(horizontal="center", vertical="center")
        ws1['E1'].font = Font(name='Times New Roman', size=9)
        ws1['E2'] = 'Среда КОДА; Среда Кесслер (рыбные предприятия)'
        ws1['E2'].alignment = Alignment(horizontal="center", vertical="distributed", text_rotation=90)
        ws1['E2'].font = Font(name='Times New Roman', size=9)
        ws1['F2'] = 'Среда ЭНДО'
        ws1['F2'].alignment = Alignment(horizontal="center", vertical="center", text_rotation=90)
        ws1['F2'].font = Font(name='Times New Roman', size=9)
        ws1['G2'] = 'Идентификация'
        ws1['G2'].alignment = Alignment(horizontal="center", vertical="center", text_rotation=90)
        ws1['G2'].font = Font(name='Times New Roman', size=9)
        ws1.merge_cells('H1:H2')
        ws1['H1'] = 'Дата окончания исследования'
        ws1['H1'].alignment = Alignment(horizontal="center", vertical="distributed", text_rotation=90)
        ws1['H1'].font = Font(name='Times New Roman', size=9)
        ws1.merge_cells('I1:I2')
        ws1['I1'] = 'Результат испытаний'
        ws1['I1'].alignment = Alignment(horizontal="center", vertical="center")
        ws1['I1'].font = Font(name='Times New Roman', size=9)
        ws1.merge_cells('J1:J2')
        ws1['J1'] = 'Ф.И.О и подпись исполнителя'
        ws1['J1'].alignment = Alignment(horizontal="center", vertical="distributed", text_rotation=90)
        ws1['J1'].font = Font(name='Times New Roman', size=9)
        for i in range(1, 11):
            ws1.cell(row=3, column=i).value=i
            ws1.cell(row=3, column=i).font = Font(name='Times New Roman', size=9)
            ws1.cell(row=3, column=i).alignment = Alignment(horizontal="center", vertical="center")
        ws1.oddFooter.left.text = "&[Путь]&[Файл]"
        ws1.oddFooter.right.text = "&[Страница]"
        self.get_all_data_into_table_vb(year, 'bgkp')
        for i in range(0, len(self.samples)):
            self.act = self.samples[i][3]
            self.get_date(year)
            ws1.row_dimensions[i+4].height = 25
            ws1.cell(row=i+4, column=1).value = self.date[2:-3].replace('-', '.')
            ws1.cell(row=i+4, column=1).font = Font(name='Times New Roman', size=9)
            ws1.cell(row=i+4, column=1).alignment = Alignment(horizontal="center", vertical="center")
            ws1.cell(row=i+4, column=2).value = self.samples[i][3]
            ws1.cell(row=i+4, column=2).font = Font(name='Times New Roman', size=9)
            ws1.cell(row=i+4, column=2).alignment = Alignment(horizontal="center", vertical="center")
            ws1.cell(row=i+4, column=3).value = self.samples[i][0]
            ws1.cell(row=i+4, column=3).font = Font(name='Times New Roman', size=9)
            ws1.cell(row=i+4, column=3).alignment = Alignment(horizontal="center", vertical="center")
            if self.samples[i][5] == None:
                ws1.cell(row=i+4, column=4).value = self.samples[i][2]
                ws1.cell(row=i+4, column=4).font = Font(name='Times New Roman', size=9)
                ws1.cell(row=i+4, column=4).alignment = Alignment(horizontal="left", vertical="distributed")
            else:
                ws1.cell(row=i + 4, column=4).value = f'{self.samples[i][2]} ' f'({self.samples[i][5]})'
                ws1.cell(row=i + 4, column=4).font = Font(name='Times New Roman', size=9)
                ws1.cell(row=i + 4, column=4).alignment = Alignment(horizontal="left", vertical="distributed")
            ws1.cell(row=i + 4, column=5).value = self.samples[i][10]
            ws1.cell(row=i + 4, column=5).font = Font(name='Times New Roman', size=9)
            ws1.cell(row=i + 4, column=5).alignment = Alignment(horizontal="center", vertical="distributed")
            ws1.cell(row=i + 4, column=6).value = self.samples[i][11]
            ws1.cell(row=i + 4, column=6).font = Font(name='Times New Roman', size=9)
            ws1.cell(row=i + 4, column=6).alignment = Alignment(horizontal="left", vertical="distributed")
            ws1.cell(row=i + 4, column=7).value = self.samples[i][12]
            ws1.cell(row=i + 4, column=7).font = Font(name='Times New Roman', size=9)
            ws1.cell(row=i + 4, column=7).alignment = Alignment(horizontal="center", vertical="distributed")
            ws1.cell(row=i + 4, column=8).value = self.samples[i][8]
            ws1.cell(row=i + 4, column=8).font = Font(name='Times New Roman', size=9)
            ws1.cell(row=i + 4, column=8).alignment = Alignment(horizontal="left", vertical="distributed")
            ws1.cell(row=i + 4, column=9).value = self.samples[i][9]
            ws1.cell(row=i + 4, column=9).font = Font(name='Times New Roman', size=9)
            ws1.cell(row=i + 4, column=9).alignment = Alignment(horizontal="left", vertical="distributed")
            ws1.cell(row=i + 4, column=10).value = f'Ф/лаб {self.samples[i][6]}\n' f'В/лаб {self.samples[i][7]}'
            ws1.cell(row=i + 4, column=10).font = Font(name='Times New Roman', size=9)
            ws1.cell(row=i + 4, column=10).alignment = Alignment(horizontal="left", vertical="distributed")
        ws2 = wb.create_sheet("ПКФ", 1)
        ws2.page_setup.orientation = ws2.ORIENTATION_LANDSCAPE
        ws2.page_margins = PageMargins(left=1 / 2.54, right=1 / 2.54, top=2 / 2.54, bottom=2 / 2.54)
        ws2.oddHeader.left.text = "17-92  РЖ Микробиологические исследования смывов"
        ws2.row_dimensions[1].height = 30
        ws2.row_dimensions[2].height = 90
        ws2.column_dimensions['A'].width = 8
        ws2.column_dimensions['B'].width = 6
        ws2.column_dimensions['C'].width = 6
        ws2.column_dimensions['D'].width = 32
        ws2.column_dimensions['E'].width = 8
        ws2.column_dimensions['F'].width = 8
        ws2.column_dimensions['G'].width = 8
        ws2.column_dimensions['H'].width = 8
        ws2.column_dimensions['I'].width = 8
        ws2.column_dimensions['J'].width = 18
        ws2.column_dimensions['K'].width = 20
        ws2.print_title_rows = '1:3'
        ws2.print_title_cols = 'A:K'
        ws2.merge_cells('A1:A2')
        ws2['A1'] = 'Дата поступления'
        ws2['A1'].alignment = Alignment(horizontal="center", vertical="center", text_rotation=90)
        ws2['A1'].font = Font(name='Times New Roman', size=9)
        ws2.merge_cells('B1:B2')
        ws2['B1'] = '№ акта'
        ws2['B1'].alignment = Alignment(horizontal="center", vertical="center")
        ws2['B1'].font = Font(name='Times New Roman', size=9)
        ws2.merge_cells('C1:C2')
        ws2['C1'] = '№ п/п'
        ws2['C1'].alignment = Alignment(horizontal="center", vertical="center")
        ws2['C1'].font = Font(name='Times New Roman', size=9)
        ws2.merge_cells('D1:D2')
        ws2['D1'] = 'Место взятия смыва'
        ws2['D1'].alignment = Alignment(horizontal="center", vertical="center")
        ws2['D1'].font = Font(name='Times New Roman', size=9)
        ws2.merge_cells('E1:H1')
        ws2['E1'] = 'Исследование на сальмонеллы'
        ws2['E1'].alignment = Alignment(horizontal="center", vertical="center")
        ws2['E1'].font = Font(name='Times New Roman', size=9)
        ws2['E2'] = 'Забуференная пептонная вода'
        ws2['E2'].alignment = Alignment(horizontal="center", vertical="distributed", text_rotation=90)
        ws2['E2'].font = Font(name='Times New Roman', size=9)
        ws2['F2'] = 'Селенит'
        ws2['F2'].alignment = Alignment(horizontal="center", vertical="center", text_rotation=90)
        ws2['F2'].font = Font(name='Times New Roman', size=9)
        ws2['G2'] = 'Среды ВСАК, Плоскирева, Эндо'
        ws2['G2'].alignment = Alignment(horizontal="center", vertical="distributed", text_rotation=90)
        ws2['G2'].font = Font(name='Times New Roman', size=9)
        ws2['H2'] = 'Идентификация'
        ws2['H2'].alignment = Alignment(horizontal="center", vertical="center", text_rotation=90)
        ws2['H2'].font = Font(name='Times New Roman', size=9)
        ws2.merge_cells('I1:I2')
        ws2['I1'] = 'Дата окончания исследования'
        ws2['I1'].alignment = Alignment(horizontal="center", vertical="distributed", text_rotation=90)
        ws2['I1'].font = Font(name='Times New Roman', size=9)
        ws2.merge_cells('J1:J2')
        ws2['J1'] = 'Результат испытаний'
        ws2['J1'].alignment = Alignment(horizontal="center", vertical="center")
        ws2['J1'].font = Font(name='Times New Roman', size=9)
        ws2.merge_cells('K1:K2')
        ws2['K1'] = 'Ф.И.О и подпись исполнителя'
        ws2['K1'].alignment = Alignment(horizontal="center", vertical="distributed", text_rotation=90)
        ws2['K1'].font = Font(name='Times New Roman', size=9)
        for i in range(1, 11):
            ws2.cell(row=3, column=i).value = i
            ws2.cell(row=3, column=i).font = Font(name='Times New Roman', size=9)
            ws2.cell(row=3, column=i).alignment = Alignment(horizontal="center", vertical="center")
        ws2.oddFooter.left.text = "&[Путь]&[Файл]"
        ws2.oddFooter.right.text = "&[Страница]"
        self.get_all_data_into_table_vb(year, 'pkf')
        for i in range(0, len(self.samples)):
            self.act = self.samples[i][3]
            self.get_date(year)
            ws2.row_dimensions[i + 4].height = 25
            ws2.cell(row=i + 4, column=1).value = self.date[2:-3].replace('-', '.')
            ws2.cell(row=i + 4, column=1).font = Font(name='Times New Roman', size=9)
            ws2.cell(row=i + 4, column=1).alignment = Alignment(horizontal="center", vertical="center")
            ws2.cell(row=i + 4, column=2).value = self.samples[i][3]
            ws2.cell(row=i + 4, column=2).font = Font(name='Times New Roman', size=9)
            ws2.cell(row=i + 4, column=2).alignment = Alignment(horizontal="center", vertical="center")
            ws2.cell(row=i + 4, column=3).value = self.samples[i][0]
            ws2.cell(row=i + 4, column=3).font = Font(name='Times New Roman', size=9)
            ws2.cell(row=i + 4, column=3).alignment = Alignment(horizontal="center", vertical="center")
            if self.samples[i][5] == None:
                ws2.cell(row=i + 4, column=4).value = self.samples[i][2]
                ws2.cell(row=i + 4, column=4).font = Font(name='Times New Roman', size=9)
                ws2.cell(row=i + 4, column=4).alignment = Alignment(horizontal="left", vertical="distributed")
            else:
                ws2.cell(row=i + 4, column=4).value = f'{self.samples[i][2]} ' f'({self.samples[i][5]})'
                ws2.cell(row=i + 4, column=4).font = Font(name='Times New Roman', size=9)
                ws2.cell(row=i + 4, column=4).alignment = Alignment(horizontal="left", vertical="distributed")
            ws2.cell(row=i + 4, column=5).value = self.samples[i][10]
            ws2.cell(row=i + 4, column=5).font = Font(name='Times New Roman', size=9)
            ws2.cell(row=i + 4, column=5).alignment = Alignment(horizontal="center", vertical="distributed")
            ws2.cell(row=i + 4, column=6).value = self.samples[i][11]
            ws2.cell(row=i + 4, column=6).font = Font(name='Times New Roman', size=9)
            ws2.cell(row=i + 4, column=6).alignment = Alignment(horizontal="left", vertical="distributed")
            ws2.cell(row=i + 4, column=7).value = self.samples[i][12]
            ws2.cell(row=i + 4, column=7).font = Font(name='Times New Roman', size=9)
            ws2.cell(row=i + 4, column=7).alignment = Alignment(horizontal="center", vertical="distributed")
            ws2.cell(row=i + 4, column=8).value = self.samples[i][13]
            ws2.cell(row=i + 4, column=8).font = Font(name='Times New Roman', size=9)
            ws2.cell(row=i + 4, column=8).alignment = Alignment(horizontal="left", vertical="distributed")
            ws2.cell(row=i + 4, column=9).value = self.samples[i][8]
            ws2.cell(row=i + 4, column=9).font = Font(name='Times New Roman', size=9)
            ws2.cell(row=i + 4, column=9).alignment = Alignment(horizontal="left", vertical="distributed")
            ws2.cell(row=i + 4, column=10).value = self.samples[i][9]
            ws2.cell(row=i + 4, column=10).font = Font(name='Times New Roman', size=9)
            ws2.cell(row=i + 4, column=10).alignment = Alignment(horizontal="left", vertical="distributed")
            ws2.cell(row=i + 4, column=11).value = f'Ф/лаб {self.samples[i][6]}\n' f'В/лаб {self.samples[i][7]}'
            ws2.cell(row=i + 4, column=11).font = Font(name='Times New Roman', size=9)
            ws2.cell(row=i + 4, column=11).alignment = Alignment(horizontal="left", vertical="distributed")
        ws3 = wb.create_sheet("Листерии", 2)
        ws3.page_setup.orientation = ws3.ORIENTATION_LANDSCAPE
        ws3.page_margins = PageMargins(left=1 / 2.54, right=1 / 2.54, top=2 / 2.54, bottom=2 / 2.54)
        ws3.oddHeader.left.text = "17-92  РЖ Микробиологические исследования смывов"
        ws3.row_dimensions[1].height = 30
        ws3.row_dimensions[2].height = 90
        ws3.column_dimensions['A'].width = 8
        ws3.column_dimensions['B'].width = 6
        ws3.column_dimensions['C'].width = 6
        ws3.column_dimensions['D'].width = 28
        ws3.column_dimensions['E'].width = 6
        ws3.column_dimensions['F'].width = 6
        ws3.column_dimensions['G'].width = 6
        ws3.column_dimensions['H'].width = 6
        ws3.column_dimensions['I'].width = 6
        ws3.column_dimensions['J'].width = 6
        ws3.column_dimensions['K'].width = 6
        ws3.column_dimensions['L'].width = 8
        ws3.column_dimensions['M'].width = 15
        ws3.column_dimensions['N'].width = 15
        ws3.print_title_rows = '1:3'
        ws3.print_title_cols = 'A:K'
        ws3.merge_cells('A1:A2')
        ws3['A1'] = 'Дата поступления'
        ws3['A1'].alignment = Alignment(horizontal="center", vertical="center", text_rotation=90)
        ws3['A1'].font = Font(name='Times New Roman', size=8)
        ws3.merge_cells('B1:B2')
        ws3['B1'] = '№ акта'
        ws3['B1'].alignment = Alignment(horizontal="center", vertical="center")
        ws3['B1'].font = Font(name='Times New Roman', size=8)
        ws3.merge_cells('C1:C2')
        ws3['C1'] = '№ п/п'
        ws3['C1'].alignment = Alignment(horizontal="center", vertical="center")
        ws3['C1'].font = Font(name='Times New Roman', size=8)
        ws3.merge_cells('D1:D2')
        ws3['D1'] = 'Место взятия смыва'
        ws3['D1'].alignment = Alignment(horizontal="center", vertical="center")
        ws3['D1'].font = Font(name='Times New Roman', size=8)
        ws3.merge_cells('E1:K1')
        ws3['E1'] = 'Исследование на листерии'
        ws3['E1'].alignment = Alignment(horizontal="center", vertical="center")
        ws3['E1'].font = Font(name='Times New Roman', size=8)
        ws3['E2'] = 'Среда Фрейзера 1'
        ws3['E2'].alignment = Alignment(horizontal="center", vertical="distributed", text_rotation=90)
        ws3['E2'].font = Font(name='Times New Roman', size=7)
        ws3['F2'] = 'Среда Палкам'
        ws3['F2'].alignment = Alignment(horizontal="center", vertical="center", text_rotation=90)
        ws3['F2'].font = Font(name='Times New Roman', size=7)
        ws3['G2'] = 'Среда АЛОЭ'
        ws3['G2'].alignment = Alignment(horizontal="center", vertical="distributed", text_rotation=90)
        ws3['G2'].font = Font(name='Times New Roman', size=7)
        ws3['H2'] = 'Среда Фрейзера 2'
        ws3['H2'].alignment = Alignment(horizontal="center", vertical="distributed", text_rotation=90)
        ws3['H2'].font = Font(name='Times New Roman', size=7)
        ws3['I2'] = 'Среда Палкам'
        ws3['I2'].alignment = Alignment(horizontal="center", vertical="center", text_rotation=90)
        ws3['I2'].font = Font(name='Times New Roman', size=7)
        ws3['J2'] = 'Среда АЛОЭ'
        ws3['J2'].alignment = Alignment(horizontal="center", vertical="distributed", text_rotation=90)
        ws3['J2'].font = Font(name='Times New Roman', size=7)
        ws3['K2'] = 'Идентификация'
        ws3['K2'].alignment = Alignment(horizontal="center", vertical="center", text_rotation=90)
        ws3['K2'].font = Font(name='Times New Roman', size=7)
        ws3.merge_cells('L1:L2')
        ws3['L1'] = 'Дата окончания исследования'
        ws3['L1'].alignment = Alignment(horizontal="center", vertical="distributed", text_rotation=90)
        ws3['L1'].font = Font(name='Times New Roman', size=8)
        ws3.merge_cells('M1:M2')
        ws3['M1'] = 'Результат испытаний'
        ws3['M1'].alignment = Alignment(horizontal="center", vertical="center")
        ws3['M1'].font = Font(name='Times New Roman', size=7)
        ws3.merge_cells('N1:N2')
        ws3['N1'] = 'Ф.И.О и подпись исполнителя'
        ws3['N1'].alignment = Alignment(horizontal="center", vertical="distributed", text_rotation=90)
        ws3['N1'].font = Font(name='Times New Roman', size=8)
        for i in range(1, 15):
            ws3.cell(row=3, column=i).value = i
            ws3.cell(row=3, column=i).font = Font(name='Times New Roman', size=8)
            ws3.cell(row=3, column=i).alignment = Alignment(horizontal="center", vertical="center")
        ws3.oddFooter.left.text = "&[Путь]&[Файл]"
        ws3.oddFooter.right.text = "&[Страница]"
        self.get_all_data_into_table_vb(year, 'Listeria')
        for i in range(0, len(self.samples)):
            self.act = self.samples[i][3]
            self.get_date(year)
            ws3.row_dimensions[i + 4].height = 25
            ws3.cell(row=i + 4, column=1).value = self.date[2:-3].replace('-', '.')
            ws3.cell(row=i + 4, column=1).font = Font(name='Times New Roman', size=8)
            ws3.cell(row=i + 4, column=1).alignment = Alignment(horizontal="center", vertical="center")
            ws3.cell(row=i + 4, column=2).value = self.samples[i][3]
            ws3.cell(row=i + 4, column=2).font = Font(name='Times New Roman', size=8)
            ws3.cell(row=i + 4, column=2).alignment = Alignment(horizontal="center", vertical="center")
            ws3.cell(row=i + 4, column=3).value = self.samples[i][0]
            ws3.cell(row=i + 4, column=3).font = Font(name='Times New Roman', size=8)
            ws3.cell(row=i + 4, column=3).alignment = Alignment(horizontal="center", vertical="center")
            if self.samples[i][5] == None:
                ws3.cell(row=i + 4, column=4).value = self.samples[i][2]
                ws3.cell(row=i + 4, column=4).font = Font(name='Times New Roman', size=8)
                ws3.cell(row=i + 4, column=4).alignment = Alignment(horizontal="left", vertical="distributed")
            else:
                ws3.cell(row=i + 4, column=4).value = f'{self.samples[i][2]} ' f'({self.samples[i][5]})'
                ws3.cell(row=i + 4, column=4).font = Font(name='Times New Roman', size=8)
                ws3.cell(row=i + 4, column=4).alignment = Alignment(horizontal="left", vertical="distributed")
            ws3.cell(row=i + 4, column=5).value = self.samples[i][10]
            ws3.cell(row=i + 4, column=5).font = Font(name='Times New Roman', size=8)
            ws3.cell(row=i + 4, column=5).alignment = Alignment(horizontal="center", vertical="distributed")
            ws3.cell(row=i + 4, column=6).value = self.samples[i][11]
            ws3.cell(row=i + 4, column=6).font = Font(name='Times New Roman', size=8)
            ws3.cell(row=i + 4, column=6).alignment = Alignment(horizontal="left", vertical="distributed")
            ws3.cell(row=i + 4, column=7).value = self.samples[i][12]
            ws3.cell(row=i + 4, column=7).font = Font(name='Times New Roman', size=8)
            ws3.cell(row=i + 4, column=7).alignment = Alignment(horizontal="center", vertical="distributed")
            ws3.cell(row=i + 4, column=8).value = self.samples[i][13]
            ws3.cell(row=i + 4, column=8).font = Font(name='Times New Roman', size=8)
            ws3.cell(row=i + 4, column=8).alignment = Alignment(horizontal="left", vertical="distributed")
            ws3.cell(row=i + 4, column=9).value = self.samples[i][14]
            ws3.cell(row=i + 4, column=9).font = Font(name='Times New Roman', size=8)
            ws3.cell(row=i + 4, column=9).alignment = Alignment(horizontal="left", vertical="distributed")
            ws3.cell(row=i + 4, column=10).value = self.samples[i][15]
            ws3.cell(row=i + 4, column=10).font = Font(name='Times New Roman', size=8)
            ws3.cell(row=i + 4, column=10).alignment = Alignment(horizontal="left", vertical="distributed")
            ws3.cell(row=i + 4, column=11).value = self.samples[i][16]
            ws3.cell(row=i + 4, column=11).font = Font(name='Times New Roman', size=8)
            ws3.cell(row=i + 4, column=11).alignment = Alignment(horizontal="left", vertical="distributed")
            ws3.cell(row=i + 4, column=12).value = self.samples[i][8]
            ws3.cell(row=i + 4, column=12).font = Font(name='Times New Roman', size=8)
            ws3.cell(row=i + 4, column=12).alignment = Alignment(horizontal="left", vertical="distributed")
            ws3.cell(row=i + 4, column=13).value = self.samples[i][9]
            ws3.cell(row=i + 4, column=13).font = Font(name='Times New Roman', size=8)
            ws3.cell(row=i + 4, column=13).alignment = Alignment(horizontal="left", vertical="distributed")
            ws3.cell(row=i + 4, column=14).value = f'Ф/лаб {self.samples[i][6]}\n' f'В/лаб {self.samples[i][7]}'
            ws3.cell(row=i + 4, column=14).font = Font(name='Times New Roman', size=8)
            ws3.cell(row=i + 4, column=14).alignment = Alignment(horizontal="left", vertical="distributed")
        ws4 = wb.create_sheet("КМАФАнМ", 3)
        ws4.page_setup.orientation = ws3.ORIENTATION_LANDSCAPE
        ws4.page_margins = PageMargins(left=1 / 2.54, right=1 / 2.54, top=2 / 2.54, bottom=2 / 2.54)
        ws4.oddHeader.left.text = "17-92  РЖ Микробиологические исследования смывов"
        ws4.row_dimensions[1].height = 30
        ws4.row_dimensions[2].height = 90
        ws4.column_dimensions['A'].width = 11
        ws4.column_dimensions['B'].width = 9
        ws4.column_dimensions['C'].width = 9
        ws4.column_dimensions['D'].width = 33
        ws4.column_dimensions['E'].width = 9
        ws4.column_dimensions['F'].width = 9
        ws4.column_dimensions['G'].width = 11
        ws4.column_dimensions['H'].width = 18
        ws4.column_dimensions['I'].width = 19
        ws4.print_title_rows = '1:3'
        ws4.print_title_cols = 'A:I'
        ws4.merge_cells('A1:A2')
        ws4['A1'] = 'Дата поступления'
        ws4['A1'].alignment = Alignment(horizontal="center", vertical="center", text_rotation=90)
        ws4['A1'].font = Font(name='Times New Roman', size=8)
        ws4.merge_cells('B1:B2')
        ws4['B1'] = '№ акта'
        ws4['B1'].alignment = Alignment(horizontal="center", vertical="center")
        ws4['B1'].font = Font(name='Times New Roman', size=8)
        ws4.merge_cells('C1:C2')
        ws4['C1'] = '№ п/п'
        ws4['C1'].alignment = Alignment(horizontal="center", vertical="center")
        ws4['C1'].font = Font(name='Times New Roman', size=8)
        ws4.merge_cells('D1:D2')
        ws4['D1'] = 'Место взятия смыва'
        ws4['D1'].alignment = Alignment(horizontal="center", vertical="center")
        ws4['D1'].font = Font(name='Times New Roman', size=8)
        ws4.merge_cells('E1:F1')
        ws4['E1'] = 'Исследование на ОМЧ'
        ws4['E1'].alignment = Alignment(horizontal="center", vertical="center")
        ws4['E1'].font = Font(name='Times New Roman', size=8)
        ws4['E2'] = 'Среда накопления'
        ws4['E2'].alignment = Alignment(horizontal="center", vertical="distributed", text_rotation=90)
        ws4['E2'].font = Font(name='Times New Roman', size=7)
        ws4['F2'] = 'МПА'
        ws4['F2'].alignment = Alignment(horizontal="center", vertical="center", text_rotation=90)
        ws4['F2'].font = Font(name='Times New Roman', size=7)
        ws4.merge_cells('G1:G2')
        ws4['G1'] = 'Дата окончания исследования'
        ws4['G1'].alignment = Alignment(horizontal="center", vertical="distributed", text_rotation=90)
        ws4['G1'].font = Font(name='Times New Roman', size=8)
        ws4.merge_cells('H1:H2')
        ws4['H1'] = 'Результат испытаний'
        ws4['H1'].alignment = Alignment(horizontal="center", vertical="center")
        ws4['H1'].font = Font(name='Times New Roman', size=7)
        ws4.merge_cells('I1:I2')
        ws4['I1'] = 'Ф.И.О и подпись исполнителя'
        ws4['I1'].alignment = Alignment(horizontal="center", vertical="distributed", text_rotation=90)
        ws4['I1'].font = Font(name='Times New Roman', size=8)
        for i in range(1, 10):
            ws4.cell(row=3, column=i).value = i
            ws4.cell(row=3, column=i).font = Font(name='Times New Roman', size=8)
            ws4.cell(row=3, column=i).alignment = Alignment(horizontal="center", vertical="center")
        ws4.oddFooter.left.text = "&[Путь]&[Файл]"
        ws4.oddFooter.right.text = "&[Страница]"
        self.get_all_data_into_table_vb(year, 'kmafanm')
        for i in range(0, len(self.samples)):
            self.act = self.samples[i][3]
            self.get_date(year)
            ws4.row_dimensions[i + 4].height = 25
            ws4.cell(row=i + 4, column=1).value = self.date[2:-3].replace('-', '.')
            ws4.cell(row=i + 4, column=1).font = Font(name='Times New Roman', size=8)
            ws4.cell(row=i + 4, column=1).alignment = Alignment(horizontal="center", vertical="center")
            ws4.cell(row=i + 4, column=2).value = self.samples[i][3]
            ws4.cell(row=i + 4, column=2).font = Font(name='Times New Roman', size=8)
            ws4.cell(row=i + 4, column=2).alignment = Alignment(horizontal="center", vertical="center")
            ws4.cell(row=i + 4, column=3).value = self.samples[i][0]
            ws4.cell(row=i + 4, column=3).font = Font(name='Times New Roman', size=8)
            ws4.cell(row=i + 4, column=3).alignment = Alignment(horizontal="center", vertical="center")
            if self.samples[i][5] == None:
                ws4.cell(row=i + 4, column=4).value = self.samples[i][2]
                ws4.cell(row=i + 4, column=4).font = Font(name='Times New Roman', size=8)
                ws4.cell(row=i + 4, column=4).alignment = Alignment(horizontal="left", vertical="distributed")
            else:
                ws4.cell(row=i + 4, column=4).value = f'{self.samples[i][2]} ' f'({self.samples[i][5]})'
                ws4.cell(row=i + 4, column=4).font = Font(name='Times New Roman', size=8)
                ws4.cell(row=i + 4, column=4).alignment = Alignment(horizontal="left", vertical="distributed")
            ws4.cell(row=i + 4, column=5).value = self.samples[i][10]
            ws4.cell(row=i + 4, column=5).font = Font(name='Times New Roman', size=8)
            ws4.cell(row=i + 4, column=5).alignment = Alignment(horizontal="center", vertical="distributed")
            ws4.cell(row=i + 4, column=6).value = self.samples[i][11]
            ws4.cell(row=i + 4, column=6).font = Font(name='Times New Roman', size=8)
            ws4.cell(row=i + 4, column=6).alignment = Alignment(horizontal="left", vertical="distributed")
            ws4.cell(row=i + 4, column=7).value = self.samples[i][8]
            ws4.cell(row=i + 4, column=7).font = Font(name='Times New Roman', size=8)
            ws4.cell(row=i + 4, column=7).alignment = Alignment(horizontal="left", vertical="distributed")
            ws4.cell(row=i + 4, column=8).value = self.samples[i][9]
            ws4.cell(row=i + 4, column=8).font = Font(name='Times New Roman', size=8)
            ws4.cell(row=i + 4, column=8).alignment = Alignment(horizontal="left", vertical="distributed")
            ws4.cell(row=i + 4, column=9).value = f'Ф/лаб {self.samples[i][6]}\n' f'В/лаб {self.samples[i][7]}'
            ws4.cell(row=i + 4, column=9).font = Font(name='Times New Roman', size=8)
            ws4.cell(row=i + 4, column=9).alignment = Alignment(horizontal="left", vertical="distributed")
        ws5 = wb.create_sheet("ВОДА", 4)
        ws5.page_setup.orientation = ws5.ORIENTATION_LANDSCAPE
        ws5.page_margins = PageMargins(left=1 / 2.54, right=1 / 2.54, top=2 / 2.54, bottom=2 / 2.54)
        ws5.oddHeader.left.text = "17-92  РЖ Микробиологические исследования смывов"
        ws5.row_dimensions[1].height = 30
        ws5.row_dimensions[2].height = 90
        ws5.column_dimensions['A'].width = 11
        ws5.column_dimensions['B'].width = 9
        ws5.column_dimensions['C'].width = 9
        ws5.column_dimensions['D'].width = 33
        ws5.column_dimensions['E'].width = 6
        ws5.column_dimensions['F'].width = 6
        ws5.column_dimensions['G'].width = 6
        ws5.column_dimensions['H'].width = 7
        ws5.column_dimensions['I'].width = 7
        ws5.column_dimensions['J'].width = 14
        ws5.column_dimensions['K'].width = 19
        ws5.print_title_rows = '1:3'
        ws5.print_title_cols = 'A:I'
        ws5.merge_cells('A1:A2')
        ws5['A1'] = 'Дата и время поступления'
        ws5['A1'].alignment = Alignment(horizontal="center", vertical="center", text_rotation=90)
        ws5['A1'].font = Font(name='Times New Roman', size=8)
        ws5.merge_cells('B1:B2')
        ws5['B1'] = '№ акта'
        ws5['B1'].alignment = Alignment(horizontal="center", vertical="center")
        ws5['B1'].font = Font(name='Times New Roman', size=8)
        ws5.merge_cells('C1:C2')
        ws5['C1'] = '№ п/п'
        ws5['C1'].alignment = Alignment(horizontal="center", vertical="center")
        ws5['C1'].font = Font(name='Times New Roman', size=8)
        ws5.merge_cells('D1:D2')
        ws5['D1'] = 'Наименование пробы'
        ws5['D1'].alignment = Alignment(horizontal="center", vertical="center")
        ws5['D1'].font = Font(name='Times New Roman', size=8)
        ws5.merge_cells('E1:G1')
        ws5['E1'] = 'ОМЧ'
        ws5['E1'].alignment = Alignment(horizontal="center", vertical="center")
        ws5['E1'].font = Font(name='Times New Roman', size=8)
        ws5['E2'] = '1'
        ws5['E2'].alignment = Alignment(horizontal="center", vertical="distributed", text_rotation=90)
        ws5['E2'].font = Font(name='Times New Roman', size=7)
        ws5['F2'] = '2'
        ws5['F2'].alignment = Alignment(horizontal="center", vertical="center", text_rotation=90)
        ws5['F2'].font = Font(name='Times New Roman', size=7)
        ws5['G2'] = 'Результат'
        ws5['G2'].alignment = Alignment(horizontal="center", vertical="center", text_rotation=90)
        ws5['G2'].font = Font(name='Times New Roman', size=7)
        ws5.merge_cells('H1:H2')
        ws5['H1'] = 'ОКБ'
        ws5['H1'].alignment = Alignment(horizontal="center", vertical="distributed")
        ws5['H1'].font = Font(name='Times New Roman', size=8)
        ws5.merge_cells('I1:I2')
        ws5['I1'] = 'ТКБ'
        ws5['I1'].alignment = Alignment(horizontal="center", vertical="distributed")
        ws5['I1'].font = Font(name='Times New Roman', size=8)
        ws5.merge_cells('J1:J2')
        ws5['J1'] = 'Дата и время окончания исследования'
        ws5['J1'].alignment = Alignment(horizontal="center", vertical="distributed", text_rotation=90)
        ws5['J1'].font = Font(name='Times New Roman', size=8)
        ws5.merge_cells('K1:K2')
        ws5['K1'] = 'Ф.И.О и подпись исполнителя'
        ws5['K1'].alignment = Alignment(horizontal="center", vertical="distributed", text_rotation=90)
        ws5['K1'].font = Font(name='Times New Roman', size=8)
        for i in range(1, 12):
            ws5.cell(row=3, column=i).value = i
            ws5.cell(row=3, column=i).font = Font(name='Times New Roman', size=8)
            ws5.cell(row=3, column=i).alignment = Alignment(horizontal="center", vertical="center")
        ws5.oddFooter.left.text = "&[Путь]&[Файл]"
        ws5.oddFooter.right.text = "&[Страница]"
        self.get_all_data_into_table_vb(year, 'water')
        for i in range(0, len(self.samples)):
            self.act = self.samples[i][3]
            ws5.row_dimensions[i + 4].height = 25
            ws5.cell(row=i + 4, column=1).value = self.samples[i][5]
            ws5.cell(row=i + 4, column=1).font = Font(name='Times New Roman', size=8)
            ws5.cell(row=i + 4, column=1).alignment = Alignment(horizontal="center", vertical="center")
            ws5.cell(row=i + 4, column=2).value = self.samples[i][3]
            ws5.cell(row=i + 4, column=2).font = Font(name='Times New Roman', size=8)
            ws5.cell(row=i + 4, column=2).alignment = Alignment(horizontal="center", vertical="center")
            ws5.cell(row=i + 4, column=3).value = self.samples[i][0]
            ws5.cell(row=i + 4, column=3).font = Font(name='Times New Roman', size=8)
            ws5.cell(row=i + 4, column=3).alignment = Alignment(horizontal="center", vertical="center")
            ws5.cell(row=i + 4, column=4).value = self.samples[i][2]
            ws5.cell(row=i + 4, column=4).font = Font(name='Times New Roman', size=8)
            ws5.cell(row=i + 4, column=4).alignment = Alignment(horizontal="left", vertical="distributed")
            ws5.cell(row=i + 4, column=5).value = self.samples[i][9]
            ws5.cell(row=i + 4, column=5).font = Font(name='Times New Roman', size=8)
            ws5.cell(row=i + 4, column=5).alignment = Alignment(horizontal="center", vertical="distributed")
            ws5.cell(row=i + 4, column=6).value = self.samples[i][10]
            ws5.cell(row=i + 4, column=6).font = Font(name='Times New Roman', size=8)
            ws5.cell(row=i + 4, column=6).alignment = Alignment(horizontal="left", vertical="distributed")
            ws5.cell(row=i + 4, column=7).value = self.samples[i][11]
            ws5.cell(row=i + 4, column=7).font = Font(name='Times New Roman', size=8)
            ws5.cell(row=i + 4, column=7).alignment = Alignment(horizontal="left", vertical="distributed")
            ws5.cell(row=i + 4, column=8).value = self.samples[i][15]
            ws5.cell(row=i + 4, column=8).font = Font(name='Times New Roman', size=8)
            ws5.cell(row=i + 4, column=8).alignment = Alignment(horizontal="left", vertical="distributed")
            ws5.cell(row=i + 4, column=9).value = self.samples[i][19]
            ws5.cell(row=i + 4, column=9).font = Font(name='Times New Roman', size=8)
            ws5.cell(row=i + 4, column=9).alignment = Alignment(horizontal="left", vertical="distributed")
            ws5.cell(row=i + 4, column=10).value = self.samples[i][8]
            ws5.cell(row=i + 4, column=10).font = Font(name='Times New Roman', size=8)
            ws5.cell(row=i + 4, column=10).alignment = Alignment(horizontal="left", vertical="distributed")
            ws5.cell(row=i + 4, column=11).value = f'Ф/лаб {self.samples[i][6]}\n' f'В/лаб {self.samples[i][7]}'
            ws5.cell(row=i + 4, column=11).font = Font(name='Times New Roman', size=8)
            ws5.cell(row=i + 4, column=11).alignment = Alignment(horizontal="left", vertical="distributed")
        ws6 = wb.create_sheet("Плесень, дрожжи", 5)
        ws6.page_setup.orientation = ws6.ORIENTATION_LANDSCAPE
        ws6.page_margins = PageMargins(left=1 / 2.54, right=1 / 2.54, top=2 / 2.54, bottom=2 / 2.54)
        ws6.oddHeader.left.text = "17-92  РЖ Микробиологические исследования смывов"
        ws6.row_dimensions[1].height = 30
        ws6.row_dimensions[2].height = 90
        ws6.column_dimensions['A'].width = 11
        ws6.column_dimensions['B'].width = 9
        ws6.column_dimensions['C'].width = 9
        ws6.column_dimensions['D'].width = 33
        ws6.column_dimensions['E'].width = 6
        ws6.column_dimensions['F'].width = 6
        ws6.column_dimensions['G'].width = 6
        ws6.column_dimensions['H'].width = 7
        ws6.column_dimensions['I'].width = 7
        ws6.column_dimensions['J'].width = 14
        ws6.column_dimensions['K'].width = 19
        ws6.print_title_rows = '1:3'
        ws6.print_title_cols = 'A:I'
        ws6.merge_cells('A1:A2')
        ws6['A1'] = 'Дата поступления'
        ws6['A1'].alignment = Alignment(horizontal="center", vertical="center", text_rotation=90)
        ws6['A1'].font = Font(name='Times New Roman', size=8)
        ws6.merge_cells('B1:B2')
        ws6['B1'] = '№ акта'
        ws6['B1'].alignment = Alignment(horizontal="center", vertical="center")
        ws6['B1'].font = Font(name='Times New Roman', size=8)
        ws6.merge_cells('C1:C2')
        ws6['C1'] = '№ п/п'
        ws6['C1'].alignment = Alignment(horizontal="center", vertical="center")
        ws6['C1'].font = Font(name='Times New Roman', size=8)
        ws6.merge_cells('D1:D2')
        ws6['D1'] = 'Наименование пробы'
        ws6['D1'].alignment = Alignment(horizontal="center", vertical="center")
        ws6['D1'].font = Font(name='Times New Roman', size=8)
        ws6.merge_cells('E1:G1')
        ws6['E1'] = 'Исследование на плесени и дрожжи'
        ws6['E1'].alignment = Alignment(horizontal="center", vertical="center")
        ws6['E1'].font = Font(name='Times New Roman', size=8)
        ws6['E2'] = 'Бульон Сабуро'
        ws6['E2'].alignment = Alignment(horizontal="center", vertical="distributed", text_rotation=90)
        ws6['E2'].font = Font(name='Times New Roman', size=7)
        ws6['F2'] = 'Агар Сабуро'
        ws6['F2'].alignment = Alignment(horizontal="center", vertical="center", text_rotation=90)
        ws6['F2'].font = Font(name='Times New Roman', size=7)
        ws6['G2'] = 'Идентификация'
        ws6['G2'].alignment = Alignment(horizontal="center", vertical="center", text_rotation=90)
        ws6['G2'].font = Font(name='Times New Roman', size=7)
        ws6.merge_cells('H1:H2')
        ws6['H1'] = 'Дата окончания исследования'
        ws6['H1'].alignment = Alignment(horizontal="center", vertical="distributed", text_rotation=90)
        ws6['H1'].font = Font(name='Times New Roman', size=8)
        ws6.merge_cells('I1:I2')
        ws6['I1'] = 'Результат испытаний'
        ws6['I1'].alignment = Alignment(horizontal="center", vertical="center")
        ws6['I1'].font = Font(name='Times New Roman', size=8)
        ws6.merge_cells('J1:J2')
        ws6['J1'] = 'Ф.И.О и подпись исполнителя'
        ws6['J1'].alignment = Alignment(horizontal="center", vertical="distributed", text_rotation=90)
        ws6['J1'].font = Font(name='Times New Roman', size=8)
        for i in range(1, 11):
            ws6.cell(row=3, column=i).value = i
            ws6.cell(row=3, column=i).font = Font(name='Times New Roman', size=8)
            ws6.cell(row=3, column=i).alignment = Alignment(horizontal="center", vertical="center")
        ws6.oddFooter.left.text = "&[Путь]&[Файл]"
        ws6.oddFooter.right.text = "&[Страница]"
        self.get_all_data_into_table_vb(year, 'mold_yeast')
        self.get_date(year)
        for i in range(0, len(self.samples)):
            self.act = self.samples[i][3]
            ws6.row_dimensions[i + 4].height = 25
            ws6.cell(row=i + 4, column=1).value = self.date[2:-3].replace('-', '.')
            ws6.cell(row=i + 4, column=1).font = Font(name='Times New Roman', size=8)
            ws6.cell(row=i + 4, column=1).alignment = Alignment(horizontal="center", vertical="center")
            ws6.cell(row=i + 4, column=2).value = self.samples[i][3]
            ws6.cell(row=i + 4, column=2).font = Font(name='Times New Roman', size=8)
            ws6.cell(row=i + 4, column=2).alignment = Alignment(horizontal="center", vertical="center")
            ws6.cell(row=i + 4, column=3).value = self.samples[i][0]
            ws6.cell(row=i + 4, column=3).font = Font(name='Times New Roman', size=8)
            ws6.cell(row=i + 4, column=3).alignment = Alignment(horizontal="center", vertical="center")
            if self.samples[i][4] == None:
                ws6.cell(row=i + 4, column=4).value = self.samples[i][2]
                ws6.cell(row=i + 4, column=4).font = Font(name='Times New Roman', size=8)
                ws6.cell(row=i + 4, column=4).alignment = Alignment(horizontal="left", vertical="distributed")
            else:
                ws6.cell(row=i + 4, column=4).value = f'{self.samples[i][2]} ' f'({self.samples[i][4]})'
                ws6.cell(row=i + 4, column=4).font = Font(name='Times New Roman', size=8)
                ws6.cell(row=i + 4, column=4).alignment = Alignment(horizontal="left", vertical="distributed")
            ws6.cell(row=i + 4, column=5).value = self.samples[i][10]
            ws6.cell(row=i + 4, column=5).font = Font(name='Times New Roman', size=8)
            ws6.cell(row=i + 4, column=5).alignment = Alignment(horizontal="center", vertical="distributed")
            ws6.cell(row=i + 4, column=6).value = self.samples[i][11]
            ws6.cell(row=i + 4, column=6).font = Font(name='Times New Roman', size=8)
            ws6.cell(row=i + 4, column=6).alignment = Alignment(horizontal="left", vertical="distributed")
            ws6.cell(row=i + 4, column=7).value = self.samples[i][5]
            ws6.cell(row=i + 4, column=7).font = Font(name='Times New Roman', size=8)
            ws6.cell(row=i + 4, column=7).alignment = Alignment(horizontal="left", vertical="distributed")
            ws6.cell(row=i + 4, column=8).value = self.samples[i][8]
            ws6.cell(row=i + 4, column=8).font = Font(name='Times New Roman', size=8)
            ws6.cell(row=i + 4, column=8).alignment = Alignment(horizontal="left", vertical="distributed")
            ws6.cell(row=i + 4, column=9).value = self.samples[i][9]
            ws6.cell(row=i + 4, column=9).font = Font(name='Times New Roman', size=8)
            ws6.cell(row=i + 4, column=9).alignment = Alignment(horizontal="left", vertical="distributed")
            ws6.cell(row=i + 4, column=10).value = f'Ф/лаб {self.samples[i][6]}\n' f'В/лаб {self.samples[i][7]}'
            ws6.cell(row=i + 4, column=10).font = Font(name='Times New Roman', size=8)
            ws6.cell(row=i + 4, column=10).alignment = Alignment(horizontal="left", vertical="distributed")
        ws7 = wb.create_sheet("Стафилококк", 6)
        ws7.page_setup.orientation = ws7.ORIENTATION_LANDSCAPE
        ws7.page_margins = PageMargins(left=1 / 2.54, right=1 / 2.54, top=2 / 2.54, bottom=2 / 2.54)
        ws7.oddHeader.left.text = "17-92  РЖ Микробиологические исследования смывов"
        ws7.row_dimensions[1].height = 30
        ws7.row_dimensions[2].height = 90
        ws7.column_dimensions['A'].width = 8
        ws7.column_dimensions['B'].width = 6
        ws7.column_dimensions['C'].width = 6
        ws7.column_dimensions['D'].width = 40
        ws7.column_dimensions['E'].width = 8
        ws7.column_dimensions['F'].width = 8
        ws7.column_dimensions['G'].width = 8
        ws7.column_dimensions['H'].width = 8
        ws7.column_dimensions['I'].width = 18
        ws7.column_dimensions['J'].width = 20
        ws7.print_title_rows = '1:3'
        ws7.print_title_cols = 'A:K'
        ws7.merge_cells('A1:A2')
        ws7['A1'] = 'Дата поступления'
        ws7['A1'].alignment = Alignment(horizontal="center", vertical="center", text_rotation=90)
        ws7['A1'].font = Font(name='Times New Roman', size=9)
        ws7.merge_cells('B1:B2')
        ws7['B1'] = '№ акта'
        ws7['B1'].alignment = Alignment(horizontal="center", vertical="center")
        ws7['B1'].font = Font(name='Times New Roman', size=9)
        ws7.merge_cells('C1:C2')
        ws7['C1'] = '№ п/п'
        ws7['C1'].alignment = Alignment(horizontal="center", vertical="center")
        ws7['C1'].font = Font(name='Times New Roman', size=9)
        ws7.merge_cells('D1:D2')
        ws7['D1'] = 'Место взятия смыва'
        ws7['D1'].alignment = Alignment(horizontal="center", vertical="center")
        ws7['D1'].font = Font(name='Times New Roman', size=9)
        ws7.merge_cells('E1:G1')
        ws7['E1'] = 'Исследование на стафилококк'
        ws7['E1'].alignment = Alignment(horizontal="center", vertical="center")
        ws7['E1'].font = Font(name='Times New Roman', size=9)
        ws7['E2'] = 'Солевой бульон'
        ws7['E2'].alignment = Alignment(horizontal="center", vertical="distributed", text_rotation=90)
        ws7['E2'].font = Font(name='Times New Roman', size=9)
        ws7['F2'] = 'ЖСА'
        ws7['F2'].alignment = Alignment(horizontal="center", vertical="center", text_rotation=90)
        ws7['F2'].font = Font(name='Times New Roman', size=9)
        ws7['G2'] = 'Плазма/маннит'
        ws7['G2'].alignment = Alignment(horizontal="center", vertical="center", text_rotation=90)
        ws7['G2'].font = Font(name='Times New Roman', size=9)
        ws7.merge_cells('H1:H2')
        ws7['H1'] = 'Дата окончания исследования'
        ws7['H1'].alignment = Alignment(horizontal="center", vertical="distributed", text_rotation=90)
        ws7['H1'].font = Font(name='Times New Roman', size=9)
        ws7.merge_cells('I1:I2')
        ws7['I1'] = 'Результат испытаний'
        ws7['I1'].alignment = Alignment(horizontal="center", vertical="center")
        ws7['I1'].font = Font(name='Times New Roman', size=9)
        ws7.merge_cells('J1:J2')
        ws7['J1'] = 'Ф.И.О и подпись исполнителя'
        ws7['J1'].alignment = Alignment(horizontal="center", vertical="distributed", text_rotation=90)
        ws7['J1'].font = Font(name='Times New Roman', size=9)
        for i in range(1, 11):
            ws7.cell(row=3, column=i).value = i
            ws7.cell(row=3, column=i).font = Font(name='Times New Roman', size=9)
            ws7.cell(row=3, column=i).alignment = Alignment(horizontal="center", vertical="center")
        ws7.oddFooter.left.text = "&[Путь]&[Файл]"
        ws7.oddFooter.right.text = "&[Страница]"
        self.get_all_data_into_table_vb(year, 'staphylococcus')
        for i in range(0, len(self.samples)):
            self.act = self.samples[i][3]
            self.get_date(year)
            ws7.row_dimensions[i + 4].height = 25
            ws7.cell(row=i + 4, column=1).value = self.date[2:-3].replace('-', '.')
            ws7.cell(row=i + 4, column=1).font = Font(name='Times New Roman', size=9)
            ws7.cell(row=i + 4, column=1).alignment = Alignment(horizontal="center", vertical="center")
            ws7.cell(row=i + 4, column=2).value = self.samples[i][3]
            ws7.cell(row=i + 4, column=2).font = Font(name='Times New Roman', size=9)
            ws7.cell(row=i + 4, column=2).alignment = Alignment(horizontal="center", vertical="center")
            ws7.cell(row=i + 4, column=3).value = self.samples[i][0]
            ws7.cell(row=i + 4, column=3).font = Font(name='Times New Roman', size=9)
            ws7.cell(row=i + 4, column=3).alignment = Alignment(horizontal="center", vertical="center")
            if self.samples[i][5] == None:
                ws7.cell(row=i + 4, column=4).value = self.samples[i][2]
                ws7.cell(row=i + 4, column=4).font = Font(name='Times New Roman', size=9)
                ws7.cell(row=i + 4, column=4).alignment = Alignment(horizontal="left", vertical="distributed")
            else:
                ws7.cell(row=i + 4, column=4).value = f'{self.samples[i][2]} ' f'({self.samples[i][5]})'
                ws7.cell(row=i + 4, column=4).font = Font(name='Times New Roman', size=9)
                ws7.cell(row=i + 4, column=4).alignment = Alignment(horizontal="left", vertical="distributed")
            ws7.cell(row=i + 4, column=5).value = self.samples[i][10]
            ws7.cell(row=i + 4, column=5).font = Font(name='Times New Roman', size=9)
            ws7.cell(row=i + 4, column=5).alignment = Alignment(horizontal="center", vertical="distributed")
            ws7.cell(row=i + 4, column=6).value = self.samples[i][11]
            ws7.cell(row=i + 4, column=6).font = Font(name='Times New Roman', size=9)
            ws7.cell(row=i + 4, column=6).alignment = Alignment(horizontal="left", vertical="distributed")
            ws7.cell(row=i + 4, column=7).value = self.samples[i][12]
            ws7.cell(row=i + 4, column=7).font = Font(name='Times New Roman', size=9)
            ws7.cell(row=i + 4, column=7).alignment = Alignment(horizontal="center", vertical="distributed")
            ws7.cell(row=i + 4, column=8).value = self.samples[i][8]
            ws7.cell(row=i + 4, column=8).font = Font(name='Times New Roman', size=9)
            ws7.cell(row=i + 4, column=8).alignment = Alignment(horizontal="left", vertical="distributed")
            ws7.cell(row=i + 4, column=9).value = self.samples[i][9]
            ws7.cell(row=i + 4, column=9).font = Font(name='Times New Roman', size=9)
            ws7.cell(row=i + 4, column=9).alignment = Alignment(horizontal="left", vertical="distributed")
            ws7.cell(row=i + 4, column=10).value = f'Ф/лаб {self.samples[i][6]}\n' f'В/лаб {self.samples[i][7]}'
            ws7.cell(row=i + 4, column=10).font = Font(name='Times New Roman', size=9)
            ws7.cell(row=i + 4, column=10).alignment = Alignment(horizontal="left", vertical="distributed")
        wb.save(f'Рабочий журнал {year} год.xlsx')

    # Протокол

    def get_gost(self, parameter, purpose):
        request = (parameter, purpose)
        select_gosts = """SELECT gost_name FROM gosts where parameter = ? and purpose = ?"""
        Database.cursor.execute(select_gosts, request)
        search_gosts = Database.cursor.fetchall()
        for gost in search_gosts:
            self.gosts.append(str(gost))

    def get_equipment(self, view):
        purpose = ''
        if view == 'bgkp':
            purpose = '%БГКП%'
        elif view == 'pkf':
            purpose = '%ПКФ%'
        elif view == 'listeria':
            purpose = '%Листерии%'
        elif view == 'kmafanm':
            purpose = '%КМАФАнМ%'
        elif view == 'water':
            purpose = '%Вода%'
        elif view == 'mold_yeast':
            purpose = '%Плесень, дрожжи%'
        elif view == 'staphylococcus':
            purpose = '%Стафилококк%'
        select_equipment = """SELECT equipment_name, factory_number, date_next_certification, certificate_number FROM 
        equipment where purpose LIKE ?"""
        Database.cursor.execute(select_equipment, (purpose, ))
        equipment = Database.cursor.fetchall()
        for device in equipment:
            self.equipment.append(list(device))

    def create_protocol(self, view, act: tk.Entry, receipt_date: tk.Entry, registration_date: tk.Entry, temperature: tk.Entry,
                        humidity: tk.Entry, inspector_post: tk.Entry, inspector_name: tk.Entry, doctor_post: tk.Entry,
                        doctor_name: tk.Entry, enabled):
        self.samples = []
        self.direction_in_db = []
        receipt_date = str(receipt_date.get())
        year = str(receipt_date)[-4:]
        self.search_direction_vb(act, year)
        self.select_statement()
        self.equipment = []
        act = int(act.get())
        self.act = act
        registration_date = str(registration_date.get())
        temperature = str(temperature.get())
        humidity = str(humidity.get())
        inspector_post = str(inspector_post.get())
        inspector_name = str(inspector_name.get())
        doctor_post = str(doctor_post.get())
        doctor_name = str(doctor_name.get())
        enabled = str(enabled.get())
        count = 1
        gost_requirements = ''
        if view == 'bgkp':
            self.get_data_into_table_bgkp_vb(year)
        elif view == 'pkf':
            self.get_data_into_table_pkf_vb(year)
        elif view == 'listeria':
            self.get_data_into_table_listeria_vb(year)
        elif view == 'kmafanm':
            self.get_data_into_table_kmafanm_vb(year)
        elif view == 'water':
            self.get_data_into_table_water_vb(year)
        elif view == 'mold_yeast':
            self.get_data_into_table_mold_yeast_vb(year)
        elif view == 'staphylococcus':
            self.get_data_into_table_staphylococcus_vb(year)
        if len(self.samples) <= 0:
            showinfo('Ошибка', 'Такой номер акта отбора не зарегистрирован')
            self.create_request_vb(view)
        else:
            end_date = ['', '', '']
            for elem in self.samples:
                elem_date = elem[8][:10].split('.')
                if end_date[0] < elem_date[0]:
                    end_date = elem_date
            doc = docx.Document()
            style = doc.styles['Normal']
            style.font.name = 'Times New Roman'
            style.font.size = Pt(12)
            section = doc.sections[0]
            section.different_first_page_header_footer = True
            first_page_header = section.first_page_header
            first_page_header = False
            style.paragraph_format.right_indent = Inches(-0.5)
            style.paragraph_format.left_indent = Inches(-0.5)
            style.paragraph_format.space_after = Inches(0)
            par_1 = doc.add_paragraph()
            run_1 = par_1.add_run('МИНИСТЕРСТВО ЗДРАВООХРАНЕНИЯ РЕСПУБЛИКИ БЕЛАРУСЬ\n')
            run_1.font.bold = True
            run_1.font.size = Pt(14)
            par_1.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run_2 = par_1.add_run(f'{self.requisites_in_db[1]}\n')
            run_2.font.bold = True
            run_3 = par_1.add_run(f'{self.requisites_in_db[2]}\n')
            run_3.font.size = Pt(11)
            run_3.font.bold = True
            run_4 = par_1.add_run('ЛАБОРАТОРНЫЙ ОТДЕЛ\n')
            run_4.font.size = Pt(11)
            run_4.font.bold = True
            if view in ['bgkp', 'listeria', 'water']:
                    run_5 = par_1.add_run(f'{self.requisites_in_db[3]}')
                    run_5.font.size = Pt(9.5)
                    run_5.font.bold = True
                    par_2 = doc.add_paragraph()
                    run_6 = par_2.add_run(f'{self.requisites_in_db[4]}')
                    run_6.font.size = Pt(9.5)
                    run_6.font.bold = True
                    par_2.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    par_2.paragraph_format.space_after = Inches(0.1)
            par_3 = doc.add_paragraph()
            run_7 = par_3.add_run(f'{self.requisites_in_db[5]}\n')
            run_7.font.bold = True
            run_8 = par_3.add_run(f'{self.requisites_in_db[6]}')
            run_8.font.bold = True
            par_4 = doc.add_paragraph()
            par_4.paragraph_format.left_indent = Inches(3.8)
            run_9 = par_4.add_run('УТВЕРЖДАЮ\n')
            run_9.font.bold = True
            run_10 = par_4.add_run(f'{self.statement_in_db[1]}\n')
            run_10.font.bold = True
            run_11 = par_4.add_run('Минского зонального ЦГиЭ')
            run_11.font.bold = True
            par_5 = doc.add_paragraph()
            run_12 = par_5.add_run(f'{self.statement_in_db[2]}')
            run_12.font.bold = True
            par_5.paragraph_format.left_indent = Inches(4.4)
            par_6 = doc.add_paragraph()
            months = ['января', 'февраля', 'марта', 'апреля', 'мая', 'июня', 'июля', 'августа', 'сентября', 'октября',
                      'ноября', 'декабря']
            registration_date_str = registration_date.split('-')
            run_13 = par_6.add_run(f'{registration_date_str[0]} ' f'{months[int(registration_date_str[1])-1]} ' 
                                    f'{registration_date_str[2]}г.\n')
            run_13.font.bold = True
            par_6.paragraph_format.left_indent = Inches(3.8)
            par_8 = doc.add_paragraph()
            run_14 = par_8.add_run(f'ПРОТОКОЛ ИСПЫТАНИЙ №{act} в/б\n')
            run_14.font.bold = True
            par_8.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
            print(end_date)
            run_15 = par_8.add_run(f'{end_date[0]} ' f'{months[int(end_date[1])-1]} '
                                    f'{end_date[2]}г.\n')
            run_15.font.bold = True
            par_9 = doc.add_paragraph()
            run_16_1 = par_9.add_run('Заказчик, адрес: ')
            run_16_1.font.bold = True
            run_16_2 = par_9.add_run(f'{self.direction_in_db[0][3]}\n')
            if view in ['bgkp', 'listeria', 'pkf', 'kmafanm', 'mold_yeast', 'staphylococcus']:
                run_17 = par_9.add_run('Идентификационный номер, наименование образца:\n')
                run_17.font.bold = True
                run_18_1 = par_9.add_run(f'№№{self.samples[0][1]}' '/' f'{self.samples[0][0]}' '-' f'{self.samples[-1][1]}' 
                                          '/' f'{self.samples[-1][0]}')
                run_18_1.font.bold = True
                if view == 'bgkp':
                    run_18_2 = par_9.add_run(' - смывы на наличие бактерий группы кишечных палочек;\n')
                if view == 'pkf':
                    run_18_2 = par_9.add_run(' - смывы на наличие бактерий рода Salmonella;\n')
                if view == 'listeria':
                    run_18_2 = par_9.add_run(' - смывы на наличие Listeria monocytogenes;\n')
                if view == 'kmafanm':
                    run_18_2 = par_9.add_run(' - смывы КМАФАнМ;\n')
                if view == 'mold_yeast':
                    run_18_2 = par_9.add_run(' - смывы на наличие плесневых грибов;\n')
                if view == 'staphylococcus':
                    run_18_2 = par_9.add_run(' - смывы на наличие Stafphylococcus aureus;\n')
            else:
                run_17 = par_9.add_run('Идентификационный номер, наименование образца, количество образца:\n')
                run_17.font.bold = True
                for sample in self.samples:
                    run_18_1 = par_9.add_run(f'№{sample[1]}' '/' f'{sample[0]}  {sample[2]}' ', ' f' {sample[4]}' ', доставлено – 0,5л;\n')
            run_19_1 = par_9.add_run('Пробы отобраны: ')
            run_19_1.font.bold = True
            registration_date = self.direction_in_db[0][2].replace('-', '.')
            run_19_2 = par_9.add_run(f'{self.direction_in_db[0][4]}' ' по акту отбора №' f'{act} ' 'в/б от ' 
                                      f'{registration_date}г., согласно договору.  Лаборатория не несет '
                                      'ответственности за отбор проб.\n')
            run_20 = par_9.add_run('ТНПА, устанавливающие методы отбора проб:\n')
            run_20.font.bold = True
            if view == 'bgkp':
                if enabled == 'ДА':
                    self.get_gost('БГКП (рыбные предприятия)', 'методы отбора')
                else:
                    self.get_gost('БГКП', 'методы отбора')
            elif view == 'pkf':
                self.get_gost('ПКФ', 'методы отбора')
            elif view == 'listeria':
                self.get_gost('Листерии', 'методы отбора')
            elif view == 'kmafanm':
                if enabled == 'ДА':
                    self.get_gost('КМАФАнМ (рыбные предприятия)', 'методы отбора')
                else:
                    self.get_gost('КМАФАнМ', 'методы отбора')
            elif view == 'mold_yeast':
                if enabled == 'ДА':
                    self.get_gost('Плесень, дрожжи (рыбные предприятия)', 'методы отбора')
                else:
                    self.get_gost('Плесень, дрожжи', 'методы отбора')
            elif view == 'staphylococcus':
                self.get_gost('Стафилококк', 'методы отбора')
            elif view == 'water':
                self.get_gost('Вода', 'методы отбора')
            for gost in self.gosts:
                run_21 = par_9.add_run('-' f'{gost[2:-3]}' ';\n')
            self.gosts = []
            run_22 = par_9.add_run('ТНПА, устанавливающие требования к образцу:\n')
            run_22.font.bold = True
            if view == 'bgkp':
                self.get_gost('БГКП (общие)', 'требования к образцу')
                if enabled == 'ДА':
                    self.get_gost('БГКП (рыбные предприятия)', 'требования к образцу')
                else:
                    self.get_gost('БГКП', 'требования к образцу')
            for gost in self.gosts:
                gost_requirements += str('-' f'{gost[2:-3]}')
                run_23 = par_9.add_run('-' f'{gost[2:-3]}' ';\n')
            self.gosts = []
            if view == 'pkf':
                self.get_gost('ПКФ', 'требования к образцу')
            if view == 'listeria':
                self.get_gost('Листерии', 'требования к образцу')
            if view == 'kmafanm':
                if enabled == 'ДА':
                    self.get_gost('КМАФАнМ (рыбные предприятия)', 'требования к образцу')
                else:
                    self.get_gost('КМАФАнМ', 'требования к образцу')
            if view == 'mold_yeast':
                if enabled == 'ДА':
                    self.get_gost('Плесень, дрожжи (рыбные предприятия)', 'требования к образцу')
                else:
                    self.get_gost('Плесень, дрожжи', 'требования к образцу')
            if view == 'staphylococcus':
                self.get_gost('Стафилококк', 'требования к образцу')
            if view == 'water':
                self.get_gost('Вода', 'требования к образцу')
            for gost in self.gosts:
                gost_requirements += str('-' f'{gost[2:-3]}')
                run_23 = par_9.add_run('-' f'{gost[2:-3]}' ';\n')
            self.gosts = []
            run_24 = par_9.add_run('ТНПА, устанавливающие методы испытаний:\n')
            run_24.font.bold = True
            if view == 'bgkp':
                if enabled == 'ДА':
                    self.get_gost('БГКП (рыбные предприятия)', 'методы испытаний')
                else:
                    self.get_gost('БГКП', 'методы испытаний')
            elif view == 'pkf':
                self.get_gost('ПКФ', 'методы испытаний')
            elif view == 'listeria':
                self.get_gost('Листерии', 'методы испытаний')
            if view == 'kmafanm':
                if enabled == 'ДА':
                    self.get_gost('КМАФАнМ (рыбные предприятия)', 'методы испытаний')
                else:
                    self.get_gost('КМАФАнМ', 'методы испытаний')
            elif view == 'mold_yeast':
                if enabled == 'ДА':
                    self.get_gost('Плесень, дрожжи (рыбные предприятия)', 'методы испытаний')
                else:
                    self.get_gost('Плесень, дрожжи', 'методы испытаний')
            elif view == 'staphylococcus':
                self.get_gost('Стафилококк', 'методы испытаний')
            elif view == 'water':
                self.get_gost('Вода', 'методы испытаний')
            for gost in self.gosts:
                run_25 = par_9.add_run('-' f'{gost[2:-3]}' ';\n')
            self.gosts = []
            count += 1
            par_10 = doc.add_paragraph()
            run_27 = par_10.add_run('Дата и время поступления образцов: ')
            run_27.font.bold = True
            run_28 = par_10.add_run(f'{self.direction_in_db[0][6]}\n')
            run_29 = par_10.add_run('Дата и время начала испытаний: ')
            run_29.font.bold = True
            run_30 = par_10.add_run(f'{self.direction_in_db[0][7]}\n')
            run_31 = par_10.add_run('Дата и время окончания испытаний: ')
            run_31.font.bold = True
            run_32 = par_10.add_run(f'{end_date[0]}.{end_date[1]}.{end_date[2]}г{self.direction_in_db[0][7][-8:]}\n')
            par_11 = doc.add_paragraph()
            run_33 = par_11.add_run('ИСПЫТАТЕЛЬНОЕ ОБОРУДОВАНИЕ И СРЕДСТВА ИЗМЕРЕНИЙ')
            run_33.font.bold = True
            par_11.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
            self.get_equipment(view)
            header_equipment = ['Наименование\n оборудования', 'Заводской\n номер',
                                'Дата проведения\n следующей\n аттестации\n (поверки)',
                                '№Свидетельства\n о поверке\n (аттестации)']
            table_equipment = doc.add_table(1, len(header_equipment), style='Table Grid')
            table_equipment.alignment = WD_TABLE_ALIGNMENT.CENTER
            head_cells = table_equipment.rows[0].cells
            for i, item in enumerate(header_equipment):
                p = head_cells[i].paragraphs[0]
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                head_row = p.add_run(item)
                head_row.font.bold = True
            for row in self.equipment:
                cells = table_equipment.add_row().cells
                for i, item in enumerate(row):
                    cells[i].text = str(item)
                for cell in cells:
                    cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            for cell in table_equipment.columns[0].cells:
                cell.width = Inches(3.0)
            for row in table_equipment.rows:
                for cell in row.cells:
                    paragraphs = cell.paragraphs
                    for paragraph in paragraphs:
                        for run in paragraph.runs:
                            font = run.font
                            font.size = Pt(9)
            microclimate = doc.add_paragraph()
            run_microclimate = microclimate.add_run(f'Параметры микроклимата: температура воздуха ({temperature})\xb0С, '
                                                    f'относительная влажность ({humidity})%')
            run_microclimate.font.size = Pt(9)
            par_12 = doc.add_paragraph()
            run_34 = par_12.add_run('РЕЗУЛЬТАТЫ  ИСПЫТАНИЙ')
            run_34.font.bold = True
            if view in ['bgkp', 'listeria', 'pkf', 'kmafanm', 'mold_yeast', 'staphylococcus']:
                par_12.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
                header_results = ['Идентифи-\nкационный\nномер', 'Наименование объекта испытаний',
                                    'Требования,\nустановленные\nв ТНПА', 'Фактическое\nзначение\nпараметров']
                count_point = 0
                count_place = 0
                point = ''
                place = ''
                for elem in self.samples:
                    if elem[5] != point and elem[5] != None:
                        count_point += 1
                        point = elem[5]
                    if elem[4] != place and elem[4] != '':
                        count_place += 1
                        place = elem[4]
                count_row = len(self.samples) + count_point + count_place
                table_results = doc.add_table(count_row+1, len(header_results), style='Table Grid')
                head_cells = table_results.rows[0].cells
                for i, item in enumerate(header_results):
                    p = head_cells[i].paragraphs[0]
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    head_row = p.add_run(item)
                    head_row.font.size = Pt(10)
                    head_row.font.bold = True
                selection_point = ''
                place_of_selection = ''
                i = 1
                for row in self.samples:
                    if row[5] != selection_point and row[5] != None:
                        selection_point_cells = table_results.rows[i].cells
                        p_selection_point = selection_point_cells[0].paragraphs[0]
                        table_results.cell(i, 0).merge(table_results.cell(i, 3))
                        selection_point_row = p_selection_point.add_run(row[5])
                        p_selection_point.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
                        selection_point_row.font.bold = True
                        selection_point = row[5]
                        count_row += 1
                        i += 1
                    if row[4] != place_of_selection and row[4] != '':
                        place_of_selection_cells = table_results.rows[i].cells
                        p_place_of_selection = place_of_selection_cells[0].paragraphs[0]
                        table_results.cell(i, 0).merge(table_results.cell(i, 3))
                        place_of_selection_row = p_place_of_selection.add_run(row[4])
                        p_place_of_selection.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
                        place_of_selection_row.font.bold = True
                        place_of_selection = row[4]
                        count_row += 1
                        i += 1
                    result_cells = table_results.rows[i].cells
                    if view == 'bgkp':
                        for j, item in enumerate([(f'{row[1]}/{row[0]}'), str(row[2]), 'БГКП н/д', str(row[9])]):
                            p_result = result_cells[j].paragraphs[0]
                            result = p_result.add_run(str(item))
                        i += 1
                    if view == 'pkf':
                        for j, item in enumerate([(f'{row[1]}/{row[0]}'), str(row[2]), 'ПКФ, в том числе бактерии\nрода Salmonella  н/д', str(row[9])]):
                            p_result = result_cells[j].paragraphs[0]
                            result = p_result.add_run(str(item))
                        i += 1
                    if view == 'listeria':
                        for j, item in enumerate([(f'{row[1]}/{row[0]}'), str(row[2]), 'L. monocytogenes\nне допускается', str(row[9])]):
                            p_result = result_cells[j].paragraphs[0]
                            result = p_result.add_run(str(item))
                        i += 1
                    if view == 'kmafanm':
                        for j, item in enumerate([(f'{row[1]}/{row[0]}'), str(row[2]), 'КОЕ н/б 300 на 1 см²', str(row[9])]):
                            p_result = result_cells[j].paragraphs[0]
                            result = p_result.add_run(str(item))
                        i += 1
                    if view == 'mold_yeast':
                        for j, item in enumerate([(f'{row[1]}/{row[0]}'), str(row[2]),
                                                  'Отсутствие на\n 100 см² поверхности', f'{str(row[9])} на 100 см²\n поверхности']):
                            p_result = result_cells[j].paragraphs[0]
                            result = p_result.add_run(str(item))
                        i += 1
                    if view == 'staphylococcus':
                        for j, item in enumerate([(f'{row[1]}/{row[0]}'), str(row[2]),
                                                  'St. aureus н/д', str(row[9])]):
                            p_result = result_cells[j].paragraphs[0]
                            result = p_result.add_run(str(item))
                        i += 1
                for cell in table_results.columns[0].cells:
                    cell.width = Inches(3.5)
                    cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                for cell in table_results.columns[1].cells:
                    cell.width = Inches(11.0)
                    cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                for cell in table_results.columns[2].cells:
                    cell.width = Inches(5.0)
                    cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                for cell in table_results.columns[3].cells:
                    cell.width = Inches(6.0)
                    cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                if view == 'bgkp':
                    par_13 = doc.add_paragraph()
                    run_35 = par_13.add_run('Примечание: БГКП - бактерии группы кишечных палочек; н/д – не допускаются; '
                                            'н/о – не обнаружено.\n')
                    run_35.font.size = Pt(7)
                elif view == 'pkf' or view == 'listeria' or view == 'staphylococcus':
                    par_13 = doc.add_paragraph()
                    run_35 = par_13.add_run('Примечание: н/д – не допускаются; н/о – не обнаружено.\n')
                    run_35.font.size = Pt(7)
                elif view == 'kmafanm':
                    par_13 = doc.add_paragraph()
                    run_35 = par_13.add_run('Примечание: КМАФАнМ - количество мезофильных аэробных и факультативно-анаэробных микроорганизмов; КОЕ – колониеобразующие единицы; н/о - не обнаружено.\n')
                    run_35.font.size = Pt(7)
                elif view == 'mold_yeast':
                    par_13 = doc.add_paragraph()
                    run_35 = par_13.add_run('Примечание: н/о - не обнаружено.\n')
                    run_35.font.size = Pt(7)
            elif view == 'water':
                count_row = len(self.samples)
                par_12.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
                header_results = ['Идентифи-\nкационный\nномер', 'ОМЧ,\nКОЕ/1 см3\nНорматив',
                                  'ОМЧ,\nКОЕ/1 см3\nРезультат', 'ОКБ,\nчисло\nбактерий\nв 100см3\nНорматив',
                                  'ОКБ,\nчисло\nбактерий\nв 100см3\nРезультат', 'ТКБ,\nчисло\nбактерий\nв 100см3\nНорматив',
                                  'ТКБ,\nчисло\nбактерий\nв 100см3\nРезультат']
                table_result = doc.add_table(1, len(header_results), style='Table Grid')
                head_cells = table_result.rows[0].cells
                for i, item in enumerate(header_results):
                    p = head_cells[i].paragraphs[0]
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    head_row = p.add_run(item)
                    head_row.font.bold = True
                for row in self.samples:
                    cells = table_result.add_row().cells
                    for i, item in enumerate([(f'{row[1]}/{row[0]}'), 'Не более\n50/1 см3', str(row[11]),
                                             'Отсутствие\nв 100см3', str(row[15]), 'Отсутствие\nв 100см3', str(row[19])]):
                        cells[i].text = str(item)
                    for cell in cells:
                        cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                for cell in table_result.columns[0].cells:
                    cell.width = Inches(7.0)
                for cell in table_result.columns[1].cells:
                    cell.width = Inches(7.0)
                for cell in table_result.columns[2].cells:
                    cell.width = Inches(7.0)
                for cell in table_result.columns[3].cells:
                    cell.width = Inches(7.0)
                for cell in table_result.columns[4].cells:
                    cell.width = Inches(9.0)
                for cell in table_result.columns[5].cells:
                    cell.width = Inches(7.0)
                for cell in table_result.columns[6].cells:
                    cell.width = Inches(9.0)
                for row in table_result.rows:
                    for cell in row.cells:
                        paragraphs = cell.paragraphs
                        for paragraph in paragraphs:
                            for run in paragraph.runs:
                                font = run.font
                                font.size = Pt(10)
                par_13 = doc.add_paragraph()
                run_35 = par_13.add_run('Примечание: н/о - не обнаружено.\n')
                run_35.font.size = Pt(8)
        par_tester = doc.add_paragraph()
        run_tester = par_tester.add_run('Испытания провели:\n')
        run_tester.font.bold = True
        run_tester = par_tester.add_run(f'Фельдшер-лаборант				           _________ {self.samples[0][6]}\n'
                                         f'Врач-лаборант			                       _________ {self.samples[0][7]}')
        par_issued = doc.add_paragraph()
        run_issued = par_issued.add_run('Протокол испытаний оформил:\n')
        run_issued.font.bold = True
        run_issued = par_issued.add_run(f'Фельдшер-лаборант				           _________ {self.samples[0][6]}')
        par_checked = doc.add_paragraph()
        run_checked = par_checked.add_run('Протокол испытаний проверил:\n')
        run_checked.font.bold = True
        run_checked = par_checked.add_run(f'{inspector_post}	           _________ {inspector_name}')
        par_conclusion = doc.add_paragraph()
        run_conclusion = par_conclusion.add_run('ЗАКЛЮЧЕНИЕ: ')
        run_conclusion.font.bold = True
        do_not_match = []
        if view == 'water':
            for elem in self.samples:
                if int(elem[11]) > 50 or elem[15] != 'Н/о в 100см3' or elem[19] != 'Н/о в 100см3':
                    do_not_match.append(f'{elem[1]}' '/' f'{elem[0]}')
            if len(do_not_match)==1:
                    run_conclusion = par_conclusion.add_run(f'результаты испытаний образца №{do_not_match[0]}' 
                                                            ' не соответствуют требованиям:\n' f'{gost_requirements}' '. ')
            if len(do_not_match)>1:
                    run_conclusion = par_conclusion.add_run(f'результаты испытаний образцов №№{", ".join (do_not_match)}' 
                                                            ' не соответствуют требованиям:\n' f'{gost_requirements}' '. ')
        if view == 'bgkp':
            for elem in self.samples:
                if elem[9] == 'Обнаружены БГКП':
                    do_not_match.append(f'{elem[1]}' '/' f'{elem[0]}')
            if len(do_not_match)==1:
                    run_conclusion = par_conclusion.add_run(f'результаты испытаний образца №{do_not_match[0]}' 
                                                            ' не соответствуют требованиям (Обнаружены БГКП):\n'
                                                            f'{gost_requirements}' '. ')
            if len(do_not_match)>1:
                    run_conclusion = par_conclusion.add_run(f'результаты испытаний образцов №№{", ".join (do_not_match)}' 
                                                            ' не соответствуют требованиям (Обнаружены БГКП):\n'
                                                            f'{gost_requirements}' '. ')
        elif view == 'pkf':
            for elem in self.samples:
                if elem[9] == 'Обнаружены бактерии рода Salmonella':
                    do_not_match.append(f'{elem[1]}' '/' f'{elem[0]}')
            if len(do_not_match)==1:
                    run_conclusion = par_conclusion.add_run(f'результаты испытаний образца №{do_not_match[0]}' 
                                                            ' не соответствуют требованиям (Обнаружены '
                                                            f'бактерии рода Salmonella):\n{gost_requirements}.')
            if len(do_not_match)>1:
                    run_conclusion = par_conclusion.add_run(f'результаты испытаний образцов №№{", ".join (do_not_match)}' 
                                                            ' не соответствуют требованиям (Обнаружены '
                                                            f'бактерии рода Salmonella):\n{gost_requirements}.')
        elif view == 'listeria':
            for elem in self.samples:
                if elem[9] == 'Обнаружены Listeria monocytogenes':
                    do_not_match.append(f'{elem[1]}' '/' f'{elem[0]}')
            if len(do_not_match)==1:
                    run_conclusion = par_conclusion.add_run(f'результаты испытаний образца №{do_not_match[0]}' 
                                                            ' не соответствуют требованиям (Обнаружены '
                                                            f'Listeria monocytogenes):\n{gost_requirements}.')
            if len(do_not_match)>1:
                    run_conclusion = par_conclusion.add_run(f'результаты испытаний образцов №№{", ".join (do_not_match)}' 
                                                            ' не соответствуют требованиям (Обнаружены '
                                                            f'Listeria monocytogenes):\n{gost_requirements}.')
        elif view == 'kmafanm':
            for elem in self.samples:
                if elem[9] != 'н/о' and int(elem[9]) > 300:
                    do_not_match.append(f'{elem[1]}' '/' f'{elem[0]}')
            if len(do_not_match)==1:
                    run_conclusion = par_conclusion.add_run(f'результаты испытаний образца №{do_not_match[0]}' 
                                                            ' не соответствуют требованиям ():\n{gost_requirements}.')
            if len(do_not_match)>1:
                    run_conclusion = par_conclusion.add_run(f'результаты испытаний образцов №№{", ".join (do_not_match)}' 
                                                            ' не соответствуют требованиям ():\n{gost_requirements}.')
        elif view == 'mold_yeast':
            for elem in self.samples:
                if elem[9] != 'н/о' and int(elem[9]) > 0:
                    do_not_match.append(f'{elem[1]}' '/' f'{elem[0]}')
            if len(do_not_match)==1:
                    run_conclusion = par_conclusion.add_run(f'результаты испытаний образца №{do_not_match[0]}' 
                                                            ' не соответствуют требованиям ():\n{gost_requirements}.')
            if len(do_not_match)>1:
                    run_conclusion = par_conclusion.add_run(f'результаты испытаний образцов №№{", ".join (do_not_match)}' 
                                                            ' не соответствуют требованиям ():\n{gost_requirements}.')
        if view == 'staphylococcus':
            for elem in self.samples:
                if elem[9] == 'Обнаружен St. aureus':
                    do_not_match.append(f'{elem[1]}' '/' f'{elem[0]}')
            if len(do_not_match)==1:
                    run_conclusion = par_conclusion.add_run(f'результаты испытаний образца №{do_not_match[0]}' 
                                                            ' не соответствуют требованиям (Обнаружен St.aureus):\n'
                                                            f'{gost_requirements}' '. ')
            if len(do_not_match)>1:
                    run_conclusion = par_conclusion.add_run(f'результаты испытаний образцов №№{", ".join (do_not_match)}' 
                                                            ' не соответствуют требованиям (Обнаружен St. aureus):\n'
                                                            f'{gost_requirements}' '. ')
        elif len(self.samples) > 1 and len(do_not_match) == 0:
            run_conclusion = par_conclusion.add_run(f'результаты испытаний образцов №№{self.samples[0][1]}' '/' 
                                                    f'{self.samples[0][0]}' '-' f'{self.samples[-1][1]}' '/' 
                                                    f'{self.samples[-1][0]} по проверенным показателям соответствуют требованиям:\n'
                                                    f'{gost_requirements}' '. \n')
        elif len(self.samples) == 1 and len(do_not_match) == 0:
            run_conclusion = par_conclusion.add_run(f'результаты испытаний образца №{self.samples[0][1]}' '/' 
                                                    f'{self.samples[0][0]} по проверенным показателям соответствуют требованиям:\n'
                                                    f'{gost_requirements}' '. \n')
        run_conclusion = par_conclusion.add_run('Оценка результатов исследований проведена по фактическим значениям '
                                                'без учета величины неопределенности измерений.')
        par_doctor = doc.add_paragraph()
        run_doctor = par_doctor.add_run(f'{doctor_post}	           _________ {doctor_name}\n')
        par_14 = doc.add_paragraph()
        if len(self.samples) > 1:
            run_36 = par_14.add_run('Результаты испытаний распространяются только на представленные заказчиком образцы. '
                                    'Данный протокол оформлен в 2-х экземплярах: 1 -й экземпляр направлен «Заказчику», '
                                    '2-й экземпляр оставлен в микробиологической лаборатории Минского зонального ЦГиЭ. '
                                    'При принятии решения использовать правило простой приемки. Протокол не может быть '
                                    'воспроизведен не в полном объеме без разрешения микробиологической лаборатории.')
            run_36.font.size = Pt(8)
        else:
            run_36 = par_14.add_run('Результаты испытаний распространяются только на представленный заказчиком образец. '
                                    'Данный протокол оформлен в 2-х экземплярах: 1 -й экземпляр направлен «Заказчику», '
                                    '2-й экземпляр оставлен в микробиологической лаборатории Минского зонального ЦГиЭ. '
                                    'При принятии решения использовать правило простой приемки. Протокол не может быть '
                                    'воспроизведен не в полном объеме без разрешения микробиологической лаборатории.')
            run_36.font.size = Pt(8)
        par_15 = doc.add_paragraph()
        run_37 = par_15.add_run('Дата выдачи протокола __________ Подпись получившего протокол __________\n Окончание протокола')
        run_37.font.size = Pt(8)
        par_15.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if count_row > 15:
            count_row -= 26
            count +=1
            print(count_row)
            while count_row-49 > 0:
                count +=1
                count_row -= 49
        header = section.header
        header_para = header.paragraphs[0]
        header_para.text = f'ПРОТОКОЛ  ИСПЫТАНИЙ №{act} в/б от {end_date[0]} ' f'{months[int(end_date[1])-1]} ' f'{end_date[2]}г.'
        header_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        footer = section.footer
        footer_para = footer.paragraphs[0]
        footer_para.text = f'Протокол составлен на {count} страницах в 2-х экземплярах                 Страница '
        date_of_protocol = '.'.join(end_date)
        if view == 'bgkp':
            doc.save(f'{year} ПРОТОКОЛЫ БГКП/{act} от {date_of_protocol}.docx')
        if view == 'pkf':
            doc.save(f'{year} ПРОТОКОЛЫ ПКФ/{act} от {date_of_protocol}.docx')
        if view == 'listeria':
            doc.save(f'{year} ПРОТОКОЛЫ ЛИСТЕРИИ/{act} от {date_of_protocol}.docx')
        if view == 'kmafanm':
            doc.save(f'{year} ПРОТОКОЛЫ КМАФАнМ/{act} от {date_of_protocol}.docx')
        if view == 'mold_yeast':
            doc.save(f'{year} ПРОТОКОЛЫ ПЛЕСЕНЬ, ДРОЖЖИ/{act} от {date_of_protocol}.docx')
        if view == 'staphylococcus':
            doc.save(f'{year} ПРОТОКОЛЫ СТАФИЛОКОКК/{act} от {date_of_protocol}.docx')
        if view == 'water':
            doc.save(f'{year} ПРОТОКОЛЫ ВОДА/{act} от {date_of_protocol}.docx')
        self.samples = []

    def get_staff(self):
        select_staffs = f"""SELECT staff FROM staff"""
        Database.cursor.execute(select_staffs, )
        staffs = Database.cursor.fetchall()
        for staff in staffs:
            self.staff.append(''.join(staff))

    def create_request_vb(self, view):
        [child.destroy() for child in self.win.winfo_children()]
        self.create_menubar()
        self.get_users()
        self.get_staff()
        win_request = tk.Toplevel(MAINPAGE.win)
        win_request.wm_title('Заполнение протокола')
        win_request.geometry("1400x650+100+100")
        tk.Label(win_request, text='Направление №:', font='20').grid(row=0, column=0)
        act = tk.Entry(win_request, font='20', width=25)
        act.grid(row=0, column=1, pady=20)
        tk.Label(win_request, text='Дата регистрации:', font='20').grid(row=0, column=2)
        receipt_date = DateEntry(win_request, font='20', width=25, date_pattern='dd-mm-YYYY')
        receipt_date.grid(row=0, column=3)
        tk.Label(win_request, text='Дата формирования протокола:', font='20').grid(row=1, column=2)
        registration_date = DateEntry(win_request, font='20', width=25, date_pattern='dd-mm-YYYY')
        registration_date.grid(row=1, column=3)
        tk.Label(win_request, text='Параметры микроклимата:', font='20').grid(row=2, column=0)
        tk.Label(win_request, text='Температура:', font='20').grid(row=3, column=0)
        temperature = tk.Entry(win_request, font='20', width=25)
        temperature.grid(row=3, column=1, padx=5, pady=20)
        tk.Label(win_request, text='Влажность:', font='20').grid(row=3, column=2)
        humidity = tk.Entry(win_request, font='20', width=25)
        humidity.grid(row=3, column=3, padx=5, pady=20)
        tk.Label(win_request, text='Протокол испытаний проверил:', font='20').grid(row=4, column=0)
        tk.Label(win_request, text='Должность:', font='20').grid(row=5, column=0)
        inspector_post_combobox = ttk.Combobox(win_request, font=f'Arial {int(MAINPAGE.screen_height / 64)}',
                                            width=f"{int(MAINPAGE.screen_width / 66)}", state='readonly')
        inspector_post_combobox['values'] = ['Заведующий лабораторным отделом', 'И.о. заведующего лабораторным отделом']
        inspector_post_combobox.grid(row=5, column=1, pady=f"{int(MAINPAGE.screen_height / 108)}")
        inspector_post_combobox.current(0)
        selected_inspector_post = StringVar(value=inspector_post_combobox.get())
        def choose_inspector_post(event):
            selected_inspector_post = StringVar(value=inspector_post_combobox.get())
            inspector_post['text'] = selected_inspector_post
        inspector_post_combobox.bind("<<ComboboxSelected>>", choose_inspector_post)
        inspector_post = tk.Entry(win_request, textvariable=selected_inspector_post)
        tk.Label(win_request, text='ФИО:', font='20').grid(row=5, column=2)
        combobox_inspector_name = ttk.Combobox(win_request, font=f'Arial {int(MAINPAGE.screen_height / 64)}', state="readonly")
        combobox_inspector_name['values'] = self.inspectors
        combobox_inspector_name.grid(row=5, column=3, pady=f'{int(MAINPAGE.screen_height / 72)}')
        combobox_inspector_name.current(0)
        get_inspector_name = StringVar(value=combobox_inspector_name.get())
        def selected_inspector_name(event):
            get_inspector_name = StringVar(value=combobox_inspector_name.get())
            inspector_name['text'] = get_inspector_name
        combobox_inspector_name.bind("<<ComboboxSelected>>", selected_inspector_name)
        inspector_name = tk.Entry(win_request, textvariable=get_inspector_name)
        tk.Label(win_request, text='Заключение подписал:', font='20').grid(row=6, column=0)
        tk.Label(win_request, text='Должность:', font='20').grid(row=7, column=0)
        doctor_post_combobox = ttk.Combobox(win_request, font=f'Arial {int(MAINPAGE.screen_height / 64)}',
                                width=f"{int(MAINPAGE.screen_width / 66)}", state='readonly')
        doctor_post_combobox['values'] = ['Врач-гигиенист', 'Врач-эпидемиолог']
        doctor_post_combobox.grid(row=7, column=1, pady=f"{int(MAINPAGE.screen_height / 108)}")
        doctor_post_combobox.current(0)
        post = StringVar(value=doctor_post_combobox.get())
        def selected_post(event):
            post = StringVar(value=doctor_post_combobox.get())
            doctor_post['text'] = post
        doctor_post_combobox.bind("<<ComboboxSelected>>", selected_post)
        doctor_post = tk.Entry(win_request, textvariable=post)
        tk.Label(win_request, text='ФИО:', font='20').grid(row=7, column=2)
        combobox_doctor_name = ttk.Combobox(win_request, font=f'Arial {int(MAINPAGE.screen_height / 64)}',
                                               state="readonly")
        combobox_doctor_name['values'] = self.staff
        combobox_doctor_name.grid(row=7, column=3, pady=f'{int(MAINPAGE.screen_height / 72)}')
        combobox_doctor_name.current(0)
        get_doctor_name = StringVar(value=combobox_doctor_name.get())
        def selected_doctor_name(event):
            get_doctor_name = StringVar(value=combobox_doctor_name.get())
            doctor_name['text'] = get_doctor_name
        combobox_doctor_name.bind("<<ComboboxSelected>>", selected_doctor_name)
        doctor_name = tk.Entry(win_request, textvariable=get_doctor_name)
        enabled = StringVar()
        if view in ['bgkp', 'mold_yeast', 'kmafanm']:
            checkbutton = ttk.Checkbutton(win_request, text="Рыбные предприятия", variable=enabled, offvalue="НЕТ",
                                          onvalue="ДА")
            checkbutton.grid(row=8, column=1, padx=5, pady=20)
        btn = tk.Button(win_request, text='Сформировать протокол', font='20',
                        command=lambda: self.create_protocol(view, act, receipt_date, registration_date, temperature,
                                                             humidity, inspector_post, inspector_name, doctor_post,
                                                             doctor_name, enabled))
        btn.grid(row=9, column=1, padx=20)
        self.inspectors = []
        self.staff = []

    # Добавление проб

    def save_sample_from_file_vb(self, selected_type: tk.Entry, identification_number: tk.Entry, file_name: tk.Entry,
                                 year, start_of_testing):
        selected_type = str(selected_type.get())
        identification_number = int(identification_number.get())
        file_name = str(file_name.get())
        self.identification_number = identification_number
        doc = docx.Document(f'{file_name}')
        text = []
        table = doc.tables[0]
        for row in table.rows:
            row_text = []
            for cell in row.cells:
                row_text.append(cell.text)
            text.append(row_text)
        arr = []
        for i in range(0, len(text)):
            if (text[i][1] == 'Руки рабочих' or text[i][1] == 'Халаты рабочих' or text[i][1] == 'Инвентарь, оборудование'
                    or text[i][1] == 'Морозильные и холодильные камеры' or text[i][1] == 'ВОЗДУХ'):
                arr.append([i, text[i][1]])
        for i in range(0, len(arr) - 1):
            for j in range(arr[i][0] + 1, arr[i + 1][0]):
                text[j][0] = arr[i][1]
        for elem in text:
            if selected_type == 'бгкп внебюджет':
                if elem[4] == 'БГКП' and elem[1] != '':
                    new_sample = (identification_number, elem[1], self.act, elem[2], elem[0])
                    insert_data_into_table_bgkp_vb = f"""INSERT INTO bgkp_vb_{year} (identificationNumber, sample_name, act, 
                    placeOfSelection, selection_point) VALUES (?, ?, ?, ?, ?);"""
                    Database.cursor.execute(insert_data_into_table_bgkp_vb, new_sample)
            elif selected_type == 'пкф внебюджет':
                if elem[4] == 'Патогенные микроорганизмы, в т.ч. сальмонеллы' and elem[1] != '':
                    new_sample = (identification_number, elem[1], elem[2], self.act, elem[0])
                    insert_data_into_table_pkf_vb = f"""INSERT INTO pkf_vb_{year} (identificationNumber, sample_name, 
                                                                                placeOfSelection, act, selection_point) 
                                                                                VALUES (?, ?, ?, ?, ?);"""
                    Database.cursor.execute(insert_data_into_table_pkf_vb, new_sample)
            elif selected_type == 'листерии внебюджет':
                if elem[4] == 'L. monocytogenes' and elem[1] != '':
                    new_sample = (identification_number, elem[1], self.act, elem[2], elem[0])
                    insert_data_into_table_listeria_vb = f"""INSERT INTO Listeria_vb_{year} (identificationNumber, sample_name, 
                                                                                        act, placeOfSelection, selection_point) 
                                                                                        VALUES (?, ?, ?, ?, ?);"""
                    Database.cursor.execute(insert_data_into_table_listeria_vb, new_sample)
            elif selected_type == 'КМАФАнМ внебюджет':
                if elem[4] == 'КМАФАнМ' and elem[1] != '':
                    new_sample = (identification_number, elem[1], self.act, elem[2], elem[0])
                    insert_data_into_table_kmafanm_vb = f"""INSERT INTO kmafanm_vb_{year} (identificationNumber, sample_name, 
                                                                                        act, placeOfSelection, selection_point) 
                                                                                        VALUES (?, ?, ?, ?, ?);"""
                    Database.cursor.execute(insert_data_into_table_kmafanm_vb, new_sample)
            elif selected_type == 'плесень и дрожжи внебюджет':
                if elem[4] == 'Плесени, дрожжи' and elem[1] != '' and elem[1] != 'Проба воздуха':
                    new_sample = (identification_number, elem[1], self.act, elem[2])
                    insert_data_into_table_mold_yeast_vb = f"""INSERT INTO mold_yeast_vb_{year} (identificationNumber, sample_name, 
                                                                                        act, placeOfSelection) 
                                                                                        VALUES (?, ?, ?, ?);"""
                    Database.cursor.execute(insert_data_into_table_mold_yeast_vb, new_sample)
        Database.db.commit()
        self.add_samples_vb(year, start_of_testing)

    def save_sample_vb(self, selected_type: tk.Entry, identification_number: tk.Entry, sample_name: tk.Entry,
                       placeOfSelection: tk.Entry, year, start_of_testing):
        selected_type = str(selected_type.get())
        identification_number = int(identification_number.get())
        sample_name = str(sample_name.get())
        placeOfSelection = str(placeOfSelection.get())
        self.identification_number = identification_number
        self.placeOfSelection = placeOfSelection
        new_sample = (identification_number, sample_name, placeOfSelection, self.act)
        if len(self.samples) > 0:
            showinfo('Ошибка', 'Проба с таким идентификационным номером уже зарегистрирована')
            self.add_samples_vb(year, start_of_testing)
        else:
            if selected_type == 'вода внебюджет':
                new_sample = (identification_number, sample_name, placeOfSelection, self.act, start_of_testing)
                insert_data_into_table_water_vb = f"""INSERT INTO water_vb_{year} (identificationNumber, sample_name, 
                placeOfSelection, act, start_of_testing) VALUES (?, ?, ?, ?, ?);"""
                Database.cursor.execute(insert_data_into_table_water_vb, new_sample)
                self.current = 0
            elif selected_type == 'КМАФАнМ внебюджет':
                insert_data_into_table_kmafanm_vb = f"""INSERT INTO kmafanm_vb_{year} (identificationNumber, sample_name, 
                placeOfSelection, act) VALUES (?, ?, ?, ?);"""
                Database.cursor.execute(insert_data_into_table_kmafanm_vb, new_sample)
                self.current = 3
            elif selected_type == 'бгкп внебюджет':
                insert_data_into_table_bgkp_vb = f"""INSERT INTO bgkp_vb_{year} (identificationNumber, sample_name, 
                placeOfSelection, act) VALUES (?, ?, ?, ?);"""
                Database.cursor.execute(insert_data_into_table_bgkp_vb, new_sample)
                self.current = 2
            elif selected_type == 'стафилококк внебюджет':
                insert_data_into_table_staphylococcus_vb = f"""INSERT INTO staphylococcus_vb_{year} (identificationNumber, sample_name, 
                placeOfSelection, act) VALUES (?, ?, ?, ?);"""
                Database.cursor.execute(insert_data_into_table_staphylococcus_vb, new_sample)
                self.current = 4
            elif selected_type == 'пкф внебюджет':
                insert_data_into_table_pkf_vb = f"""INSERT INTO pkf_vb_{year} (identificationNumber, sample_name, 
                placeOfSelection, act) VALUES (?, ?, ?, ?);"""
                Database.cursor.execute(insert_data_into_table_pkf_vb, new_sample)
                self.current = 1
            elif selected_type == 'листерии внебюджет':
                insert_data_into_table_Listeria_vb = f"""INSERT INTO Listeria_vb_{year} (identificationNumber, sample_name, 
                placeOfSelection, act) VALUES (?, ?, ?, ?);"""
                Database.cursor.execute(insert_data_into_table_Listeria_vb, new_sample)
                self.current = 5
            elif selected_type == 'плесень и дрожжи внебюджет':
                insert_data_into_table_mold_yeast_vb = f"""INSERT INTO mold_yeast_vb_{year} (identificationNumber, sample_name, 
                placeOfSelection, act) VALUES (?, ?, ?, ?);"""
                Database.cursor.execute(insert_data_into_table_mold_yeast_vb, new_sample)
                self.current = 6
            else:
                showinfo('Ошибка', 'Неверный тип данных')
            Database.db.commit()
            self.add_samples_vb(year, start_of_testing)

    def add_samples_vb(self, year, start_of_testing):
        [child.destroy() for child in self.win.winfo_children()]
        self.customer = ''
        self.samples = []
        self.create_menubar()
        win_samples = tk.Toplevel(MAINPAGE.win)
        win_samples.wm_title('Регистрация проб')
        win_samples.geometry(f"{int(MAINPAGE.screen_width/2.4)}x{int(MAINPAGE.screen_height/1.7)}+{int(MAINPAGE.screen_width/19.2)}+{int(MAINPAGE.screen_height/10.8)}")
        label = ttk.Label(win_samples, text='Тип пробы', font=f'Arial {int(MAINPAGE.screen_height/64)}')
        label.grid(row=0, column=0, pady=f'{int(MAINPAGE.screen_height/72)}')
        combobox = ttk.Combobox(win_samples, font=f'Arial {int(MAINPAGE.screen_height/64)}', state="readonly")
        combobox['values'] = ['вода внебюджет', 'пкф внебюджет', 'бгкп внебюджет', 'КМАФАнМ внебюджет', 'стафилококк внебюджет',
                         'листерии внебюджет', 'плесень и дрожжи внебюджет']
        combobox.grid(row=0, column=1, pady=f'{int(MAINPAGE.screen_height/72)}')
        combobox.current(self.current)
        sample_type = StringVar(value=combobox.get())
        def selected(event):
            sample_type = StringVar(value=combobox.get())
            selected_type['text'] = sample_type
        combobox.bind("<<ComboboxSelected>>", selected)
        selected_type = tk.Entry(win_samples, font=f'Arial {int(MAINPAGE.screen_height/64)}', width=f'{int(MAINPAGE.screen_width/70)}', textvariable=sample_type, state="readonly")
        tk.Label(win_samples, text='Идентификационный номер:', font=f'Arial {int(MAINPAGE.screen_height/64)}').grid(row=1, column=0)
        identification_number = tk.Entry(win_samples, font=f'Arial {int(MAINPAGE.screen_height/64)}', width=f'{int(MAINPAGE.screen_width/70)}')
        identification_number.grid(row=1, column=1, pady=f'{int(MAINPAGE.screen_height/72)}')
        identification_number.insert(0, self.identification_number)
        tk.Label(win_samples, text='Место отбора проб:', font=f'Arial {int(MAINPAGE.screen_height/64)}').grid(row=2, column=0)
        placeOfSelection = tk.Entry(win_samples, font=f'Arial {int(MAINPAGE.screen_height/64)}', width=f'{int(MAINPAGE.screen_width/70)}')
        placeOfSelection.grid(row=2, column=1, pady=f'{int(MAINPAGE.screen_height/72)}')
        placeOfSelection.insert(0, self.placeOfSelection)
        tk.Label(win_samples, text='Название пробы:', font=f'Arial {int(MAINPAGE.screen_height/64)}').grid(row=3, column=0)
        sample_name = tk.Entry(win_samples, font=f'Arial {int(MAINPAGE.screen_height/64)}', width=f'{int(MAINPAGE.screen_width/70)}')
        sample_name.grid(row=3, column=1, pady=f'{int(MAINPAGE.screen_height/72)}')
        tk.Label(win_samples, text='АКТ №:', font=f'Arial {int(MAINPAGE.screen_height/64)}').grid(row=4, column=0)
        tk.Label(win_samples, text=self.act, font=f'Arial {int(MAINPAGE.screen_height/64)}').grid(row=4, column=1)
        btn = tk.Button(win_samples, text='Добавить', font=f'Arial {int(MAINPAGE.screen_height/64)}',
                        command = lambda: self.save_sample_vb(selected_type, identification_number, sample_name,
                                                              placeOfSelection, year, start_of_testing))
        btn.grid(row=5, column=1, pady=f'{int(MAINPAGE.screen_height/72)}')
        tk.Label(win_samples, text='Название документа:', font=f'Arial {int(MAINPAGE.screen_height/64)}').grid(row=7, column=0)
        def open_file_selection(year, start_of_testing):
            self.filename = fd.askopenfilenames()
            self.add_samples_vb(year, start_of_testing)
        choice_btn = tk.Button(win_samples, text='Выбрать документ', font=f'Arial {int(MAINPAGE.screen_height/64)}',
                        command=lambda: open_file_selection(year, start_of_testing))
        choice_btn.grid(row=6, column=1, pady=f'{int(MAINPAGE.screen_height/72)}')
        file_name = tk.Entry(win_samples, font=f'Arial {int(MAINPAGE.screen_height/64)}', width=f'{int(MAINPAGE.screen_width/70)}')
        file_name.insert(0, self.filename)
        file_name.grid(row=7, column=1, pady=f'{int(MAINPAGE.screen_height/72)}')
        btn = tk.Button(win_samples, text='Добавить из документа', font=f'Arial {int(MAINPAGE.screen_height/64)}',
                        command=lambda: self.save_sample_from_file_vb(selected_type, identification_number, file_name,
                                                                      year, start_of_testing))
        btn.grid(row=8, column=1)

    # Направление внебюджет
    def insert_data_into_table_direction_vb(self, act: tk.Entry, receipt_date: tk.Entry, customer: tk.Entry,
                                         selector: tk.Entry, present: tk.Entry, arrival_of_samples: tk.Entry,
                                         start_of_testing: tk.Entry, additional_information: tk.Entry):
        receipt_date = str(receipt_date.get())
        receipt_date = receipt_date.replace('-', '.')
        year = str(receipt_date)[-4:]
        self.search_direction_vb(act, year)
        act = str(act.get())
        self.act = act
        customer = str(customer.get())
        if customer[0] == '(':
            customer = customer[2:-3]
        selector = str(selector.get())
        present = str(present.get())
        arrival_of_samples = f"{receipt_date} - {str(arrival_of_samples.get())}"
        start_of_testing = f'{receipt_date} - {str(start_of_testing.get())}'
        additional_information = str(additional_information.get())
        if not act or not receipt_date or not customer or not selector or not arrival_of_samples or not start_of_testing:
            showinfo('Ошибка', 'Внесены не все данные')
            self.reload_create_direction_vb()
        elif len(self.direction_in_db) == 0:
            new_direction = (act, receipt_date, customer, selector, present, arrival_of_samples, start_of_testing,
                            additional_information)
            insert_data_into_table_direction = f"""  INSERT INTO directions_vb_{year} (act, receiptDate, customer, selector, present, 
            arrivalOfSamples, startOfTesting, additionalInformation) 
            VALUES (?, ?, ?, ?, ?, ?, ?, ?);"""
            Database.cursor.execute(insert_data_into_table_direction, new_direction)
            Database.db.commit()
            self.add_samples_vb(year, start_of_testing)
        else:
            showinfo('Ошибка', 'Запись с таким номером акта уже существует')
            self.reload_create_direction_vb()

    def get_customer(self, text):
        select_customers = f"""SELECT customer FROM directions_vb_2025 WHERE customer LIKE ?"""
        Database.cursor.execute(select_customers, (f"{text}%",))
        customers = Database.cursor.fetchall()
        customer = set(customers)
        if len(customer) != 1:
            return True
        else:
            self.customer = str(customer).replace('{', '').replace('}', '')
            self.create_direction_vb()

    def create_direction_vb(self):
        [child.destroy() for child in self.win.winfo_children()]
        self.create_menubar()
        self.direction_in_db = []
        self.identification_number = 0
        self.placeOfSelection = ''
        win_direction = tk.Toplevel(MAINPAGE.win)
        win_direction.wm_title('Регистрация направления')
        win_direction.geometry(
            f"{int(MAINPAGE.screen_width / 1.2)}x{int(MAINPAGE.screen_height / 2)}+{int(MAINPAGE.screen_width / 12.8)}+{int(MAINPAGE.screen_height / 10.8)}")
        tk.Label(win_direction, text='Заказчик:', font=f'Arial {int(MAINPAGE.screen_height / 52)}').grid(row=0,
                                                                                                         column=0)
        check = (MAINPAGE.win.register(self.get_customer), "%P")
        customer = tk.Entry(win_direction, font=f'Arial {int(MAINPAGE.screen_height / 52)}',
                            width=f'{int(MAINPAGE.screen_width / 24)}',
                            validate="key", validatecommand=check)
        customer.grid(row=0, column=1, padx=5, columnspan=3, pady=f'{int(MAINPAGE.screen_height / 54)}')
        customer.insert(0, self.customer)
        tk.Label(win_direction, text='Акт №:', font=f'Arial {int(MAINPAGE.screen_height / 52)}').grid(row=1, column=0)
        act = tk.Entry(win_direction, font=f'Arial {int(MAINPAGE.screen_height / 52)}',
                       width=f'{int(MAINPAGE.screen_width / 64)}')
        act.grid(row=1, column=1, pady=f'{int(MAINPAGE.screen_height / 54)}')
        tk.Label(win_direction, text='Дата поступления:', font=f'Arial {int(MAINPAGE.screen_height / 52)}').grid(row=1,
                                                                                                                 column=2)
        receipt_date = DateEntry(win_direction, font=f'Arial {int(MAINPAGE.screen_height / 52)}',
                                 width=f'{int(MAINPAGE.screen_width / 64)}', date_pattern='dd-mm-YYYY')
        receipt_date.grid(row=1, column=3)
        tk.Label(win_direction, text='Кем отобраны образцы:', font=f'Arial {int(MAINPAGE.screen_height / 52)}').grid(
            row=2, column=0)
        selector = tk.Entry(win_direction, font=f'Arial {int(MAINPAGE.screen_height / 52)}',
                            width=f'{int(MAINPAGE.screen_width / 24)}')
        selector.grid(row=2, column=1, columnspan=3, padx=f'{int(MAINPAGE.screen_width / 384)}',
                      pady=f'{int(MAINPAGE.screen_height / 54)}')
        tk.Label(win_direction, text='Образцы отобраны\n в присутствии:',
                 font=f'Arial {int(MAINPAGE.screen_height / 52)}').grid(row=3, column=0)
        present = tk.Entry(win_direction, font=f'Arial {int(MAINPAGE.screen_height / 52)}',
                           width=f'{int(MAINPAGE.screen_width / 24)}')
        present.grid(row=3, column=1, columnspan=3, padx=f'{int(MAINPAGE.screen_width / 384)}',
                     pady=f'{int(MAINPAGE.screen_height / 54)}')
        tk.Label(win_direction, text='Время\n поступления образцов:',
                 font=f'Arial {int(MAINPAGE.screen_height / 52)}').grid(row=4, column=0)
        arrival_of_samples = tk.Entry(win_direction, font=f'Arial {int(MAINPAGE.screen_height / 52)}',
                                      width=f'{int(MAINPAGE.screen_width / 64)}')
        arrival_of_samples.grid(row=4, column=1)
        tk.Label(win_direction, text='Время\n начала испытаний:',
                 font=f'Arial {int(MAINPAGE.screen_height / 52)}').grid(row=4, column=2)
        start_of_testing = tk.Entry(win_direction, font=f'Arial {int(MAINPAGE.screen_height / 52)}',
                                    width=f'{int(MAINPAGE.screen_width / 64)}')
        start_of_testing.grid(row=4, column=3)
        tk.Label(win_direction, text='Дополнительные сведения:', font=f'Arial {int(MAINPAGE.screen_height / 52)}').grid(
            row=5, column=0)
        combobox = ttk.Combobox(win_direction, font=f'Arial {int(MAINPAGE.screen_height / 52)}',
                                width=f"{int(MAINPAGE.screen_width / 66)}", state='readonly')
        combobox['values'] = ['вода', 'пкф', 'бгкп', 'КМАФАнМ', 'стафилококк', 'листерии', 'плесень и дрожжи', 'смывы']
        combobox.grid(row=5, column=1, pady=f"{int(MAINPAGE.screen_height / 108)}")
        combobox.current(0)
        type = StringVar(value=combobox.get())
        def selected(event):
            type = StringVar(value=combobox.get())
            additional_information['text'] = type
        combobox.bind("<<ComboboxSelected>>", selected)
        additional_information = tk.Entry(win_direction, textvariable=type)
        btn = tk.Button(win_direction, text='Регистрация', font=f'Arial {int(MAINPAGE.screen_height / 52)}',
                        command=lambda: self.insert_data_into_table_direction_vb(act, receipt_date, customer, selector,
                                                                                 present, arrival_of_samples,
                                                                                 start_of_testing,
                                                                                 additional_information))
        btn.grid(row=6, column=1)

    # Удаление и добавление пользователя
    def insert_data_into_table_users(self,selected_post: tk.Entry, user_name: tk.Entry, login: tk.Entry, password: tk.Entry):
        post = str(selected_post.get())
        user_name = str(user_name.get())
        login = str(login.get())
        password = str(password.get())
        select_user = """SELECT * FROM users WHERE login = ? and password = ?"""
        Database.cursor.execute(select_user, (login, password,))
        search_user = Database.cursor.fetchall()
        for user in search_user:
            self.new_user = user
        if len(self.new_user) == 0:
            new_user = (post, user_name, login, password)
            insert_data_into_table_users = """  INSERT INTO users (post, user, login, password) VALUES (?, ?, ?, ?);"""
            Database.cursor.execute(insert_data_into_table_users, new_user)
        else:
            showinfo('Ошибка', 'Пользователь с такими данными уже существует!')
        Database.db.commit()
        self.create_menubar()
        self.reload_add_new_user()
    def add_new_user(self):
        [child.destroy() for child in self.win.winfo_children()]
        self.create_menubar()
        if self.user[3] == 'ADMIN' and self.user[4] == 'admin':
            win_user = tk.Toplevel(MAINPAGE.win)
            win_user.wm_title('Добавление нового пользователя')
            win_user.geometry(f"{int(MAINPAGE.screen_width/2)}x{int(MAINPAGE.screen_height/3.5)}+{int(MAINPAGE.screen_width/5.5)}+{int(MAINPAGE.screen_height/5.4)}")
            tk.Label(win_user, text='Должность пользователя', font=f'Arial {int(MAINPAGE.screen_height/45)}').grid(row=0, column=0)
            combobox = ttk.Combobox(win_user, font=f'Arial {int(MAINPAGE.screen_height/45)}', width=f"{int(MAINPAGE.screen_width/66)}")
            combobox['values'] = ['врач-лаборант', 'фельдшер-лаборант', 'зав. лаб. отдела', 'и.о. зав. лаб. отдела']
            combobox.grid(row=0, column=1, pady=f"{int(MAINPAGE.screen_height/108)}")
            combobox.current(1)
            post = StringVar(value=combobox.get())
            def selected(event):
                post = StringVar(value=combobox.get())
                selected_post['text'] = post
            combobox.bind("<<ComboboxSelected>>", selected)
            selected_post = tk.Entry(win_user, textvariable=post)
            tk.Label(win_user, text='ФИО пользователя', font=f'Arial {int(MAINPAGE.screen_height/45)}').grid(row=1, column=0)
            user_name = tk.Entry(win_user, font=f'Arial {int(MAINPAGE.screen_height/45)}', width=f"{int(MAINPAGE.screen_width/64)}")
            user_name.grid(row=1, column=1, padx=f"{int(MAINPAGE.screen_width/384)}", pady=f"{int(MAINPAGE.screen_height/108)}")
            tk.Label(win_user, text='Логин', font=f'Arial {int(MAINPAGE.screen_height/45)}').grid(row=2, column=0)
            login = tk.Entry(win_user, font=f'Arial {int(MAINPAGE.screen_height/45)}', width=f"{int(MAINPAGE.screen_width/64)}")
            login.grid(row=2, column=1, padx=f"{int(MAINPAGE.screen_width/384)}", pady=f"{int(MAINPAGE.screen_height/216)}")
            tk.Label(win_user, text='Пароль', font=f'Arial {int(MAINPAGE.screen_height/45)}').grid(row=3, column=0)
            password = tk.Entry(win_user, font=f'Arial {int(MAINPAGE.screen_height/45)}', width=f"{int(MAINPAGE.screen_width/64)}")
            password.grid(row=3, column=1, padx=f"{int(MAINPAGE.screen_width/384)}", pady=f"{int(MAINPAGE.screen_height/216)}")
            btn = tk.Button(win_user, text='Добавить', font=f'Arial {int(MAINPAGE.screen_height/45)}',
                            command=lambda: self.insert_data_into_table_users(selected_post, user_name, login, password))
            btn.grid(row=4, column=1)
        else:
            showinfo('Ошибка', 'У вас нет доступа к этому разделу!')
    def delete_data_into_table_users(self, user_name: tk.Entry, login: tk.Entry):
        user_name = str(user_name.get())
        login = str(login.get())
        print(user_name, login)
        delete_user = """DELETE FROM users WHERE user = ? and login = ?"""
        Database.cursor.execute(delete_user, (user_name, login, ))
        Database.db.commit()
        showinfo('Сообщение', 'Пользователь удален успешно!')
        self.create_menubar()
        self.reload_delete_user()

    def delete_user(self):
        [child.destroy() for child in self.win.winfo_children()]
        self.create_menubar()
        if self.user[3] == 'ADMIN' and self.user[4] == 'admin':
            win_user = tk.Toplevel(self.win)
            win_user.wm_title('Удаление пользователя')
            win_user.geometry(f"{int(MAINPAGE.screen_width/2.2)}x{int(MAINPAGE.screen_height/5.1)}+{int(MAINPAGE.screen_width/5.5)}+{int(MAINPAGE.screen_height/5.4)}")
            tk.Label(win_user, text='ФИО пользователя', font=f'Arial {int(MAINPAGE.screen_height/45)}').grid(row=0, column=0)
            user_name = tk.Entry(win_user, font=f'Arial {int(MAINPAGE.screen_height/45)}', width=f"{int(MAINPAGE.screen_width/64)}")
            user_name.grid(row=0, column=1, padx=f"{int(MAINPAGE.screen_width/384)}", pady=f"{int(MAINPAGE.screen_height/108)}")
            tk.Label(win_user, text='Логин', font=f'Arial {int(MAINPAGE.screen_height/45)}').grid(row=1, column=0)
            login = tk.Entry(win_user, font=f'Arial {int(MAINPAGE.screen_height/45)}', width=f"{int(MAINPAGE.screen_width/64)}")
            login.grid(row=1, column=1, padx=f"{int(MAINPAGE.screen_width/384)}", pady=f"{int(MAINPAGE.screen_height/108)}")
            btn = tk.Button(win_user, text='Удалить', font=f'Arial {int(MAINPAGE.screen_height/45)}',
                            command=lambda: self.delete_data_into_table_users(user_name, login))
            btn.grid(row=2, column=1)
        else:
            showinfo('Ошибка', 'У вас нет доступа к этому разделу!')

    # ОБОРУДОВАНИЕ

    def get_data_into_table_equipment(self):
        select_equipment = """SELECT * FROM equipment"""
        Database.cursor.execute(select_equipment)
        search_equipment = Database.cursor.fetchall()
        self.equipment = search_equipment

    def delete_equipment(self, equipment_id: tk.Entry):
        equipment_id = int(equipment_id.get())
        delete_equipment = """DELETE FROM equipment where id = ?"""
        Database.cursor.execute(delete_equipment, (equipment_id,))
        Database.db.commit()
        self.table_equipment()

    def update_equipment(self, equipment_id: tk.Entry, equipment_name: tk.Entry, factory_number: tk.Entry,
                         date_next_certification: tk.Entry, certificate_number: tk.Entry, purpose: tk.Entry):
        equipment_id = int(equipment_id.get())
        equipment_name = str(equipment_name.get())
        factory_number = str(factory_number.get())
        date_next_certification = str(date_next_certification.get())
        certificate_number = str(certificate_number.get())
        purpose = str(purpose.get())
        new_data = (equipment_name, factory_number, date_next_certification, certificate_number, purpose, equipment_id)
        update_data_into_table_equipment = """UPDATE equipment SET equipment_name = ?, factory_number = ?, 
        date_next_certification = ?, certificate_number = ?, purpose = ? where id = ?"""
        Database.cursor.execute(update_data_into_table_equipment, new_data)
        self.table_equipment()

    def add_equipment(self, equipment_name: tk.Entry, factory_number: tk.Entry, date_next_certification: tk.Entry,
                      certificate_number: tk.Entry, purpose: tk.Entry):
        equipment_name = str(equipment_name.get())
        factory_number = str(factory_number.get())
        date_next_certification = str(date_next_certification.get())
        certificate_number = str(certificate_number.get())
        purpose = str(purpose.get())
        if (len(equipment_name)>0 and len(factory_number)>0 and len(date_next_certification)>0 and
                len(certificate_number)>0 and len(purpose)>0):
            new_equipment = (equipment_name, factory_number, date_next_certification, certificate_number, purpose)
            insert_data_into_table_equipment = """INSERT INTO equipment (equipment_name, factory_number, 
            date_next_certification, certificate_number, purpose) VALUES (?, ?, ?, ?, ?);"""
            Database.cursor.execute(insert_data_into_table_equipment, new_equipment)
            Database.db.commit()
        self.table_equipment()
    def table_equipment(self):
        [child.destroy() for child in self.win.winfo_children()]
        self.get_data_into_table_equipment()
        self.create_menubar()
        top_frame = tk.Frame(self.win, bg='grey')
        bottom_frame = tk.Frame(self.win)
        top_frame.grid(row=0, column=0, sticky="news")
        bottom_frame.grid(row=1, column=0, sticky="news")
        MAINPAGE.style.theme_use("clam")
        MAINPAGE.style.configure('Treeview', background='grey', foreground='white', fieldbackground='grey', sticky='nsew',
                                 rowheight=f'{int(MAINPAGE.screen_height/30)}')
        heads = ['№', 'Наименование оборудования', 'Заводской номер', 'Дата проведения следующей аттестации (поверки)',
                 '№Свидетельства о поверке (аттестации)', 'Назначение']
        table = ttk.Treeview(top_frame, show='headings', columns=heads, height=f'{int(MAINPAGE.screen_height/80)}')
        for header in heads:
            table.heading(header, text=header, anchor='s')
            table.column(header, minwidth=40, anchor='w')
        for row in self.equipment:
            table.insert('', tk.END, values=row)
        table.column(0, stretch=False, width=f"{int(MAINPAGE.screen_width / 24)}")
        table.column(1, stretch=False, width=f"{int(MAINPAGE.screen_width / 4.2)}")
        table.column(2, stretch=False, width=f"{int(MAINPAGE.screen_width / 6.3)}")
        table.column(3, stretch=False, width=f"{int(MAINPAGE.screen_width / 6.3)}")
        table.column(4, stretch=False, width=f"{int(MAINPAGE.screen_width / 4.25)}")
        table.column(5, stretch=False, width=f"{int(MAINPAGE.screen_width / 6.3)}")
        scroll_pane = ttk.Scrollbar(top_frame, command=table.yview)
        table.configure(yscrollcommand=scroll_pane.set)
        scroll_pane.pack(side=tk.RIGHT, fill=tk.BOTH)
        table.pack(expand=tk.YES, fill=tk.BOTH)
        self.equipment = []
        tk.Label(bottom_frame, text='Удаление прибора:', font=f'Arial {int(MAINPAGE.screen_height/60)}').grid(row=0, column=4, pady=f'{int(MAINPAGE.screen_height/108)}')
        tk.Label(bottom_frame, text='Номер прибора:', font=f'Arial {int(MAINPAGE.screen_height/74)}').grid(row=1, column=2)
        equipment_id = tk.Entry(bottom_frame, font=f'Arial {int(MAINPAGE.screen_height/74)}', width=f'{int(MAINPAGE.screen_width/55)}')
        equipment_id.grid(row=1, column=4)
        btn_delete_equipment = tk.Button(bottom_frame, text='УДАЛИТЬ', font=f'Arial {int(MAINPAGE.screen_height/64)}',
                                    command=lambda: self.delete_equipment(equipment_id))
        btn_delete_equipment.grid(row=2, column=4)
        tk.Label(bottom_frame, text='Добавление прибора:', font=f'Arial {int(MAINPAGE.screen_height/60)}').grid(row=0, column=1, pady=f'{int(MAINPAGE.screen_height/108)}')
        tk.Label(bottom_frame, text='Наименование оборудования:', font=f'Arial {int(MAINPAGE.screen_height/74)}').grid(row=1, column=0)
        equipment_name = tk.Entry(bottom_frame, font=f'Arial {int(MAINPAGE.screen_height/74)}', width=f'{int(MAINPAGE.screen_width/35)}')
        equipment_name.grid(row=1, column=1, pady=f'{int(MAINPAGE.screen_height/108)}', padx=f'{int(MAINPAGE.screen_width/192)}')
        tk.Label(bottom_frame, text='Заводской номер:', font=f'Arial {int(MAINPAGE.screen_height/74)}').grid(row=2, column=0, pady=f'{int(MAINPAGE.screen_height/108)}')
        factory_number = tk.Entry(bottom_frame, font=f'Arial {int(MAINPAGE.screen_height/74)}', width=f'{int(MAINPAGE.screen_width/35)}')
        factory_number.grid(row=2, column=1, pady=f'{int(MAINPAGE.screen_height/108)}')
        tk.Label(bottom_frame, text='Дата следующей аттестации (поверки):', font=f'Arial {int(MAINPAGE.screen_height/74)}').grid(row=3, column=0, pady=f'{int(MAINPAGE.screen_height/108)}')
        date_next_certification = tk.Entry(bottom_frame, font=f'Arial {int(MAINPAGE.screen_height/74)}', width=f'{int(MAINPAGE.screen_width/35)}')
        date_next_certification.grid(row=3, column=1, pady=f'{int(MAINPAGE.screen_height/108)}')
        tk.Label(bottom_frame, text='№Свидетельства о поверке:', font=f'Arial {int(MAINPAGE.screen_height/74)}').grid(row=4, column=0, pady=f'{int(MAINPAGE.screen_height/108)}')
        certificate_number = tk.Entry(bottom_frame, font=f'Arial {int(MAINPAGE.screen_height/74)}', width=f'{int(MAINPAGE.screen_width/35)}')
        certificate_number.grid(row=4, column=1, pady=f'{int(MAINPAGE.screen_height/108)}')
        tk.Label(bottom_frame, text='Назначение', font=f'Arial {int(MAINPAGE.screen_height/74)}').grid(row=5, column=0, pady=f'{int(MAINPAGE.screen_height/108)}')
        purpose = tk.Entry(bottom_frame, font=f'Arial {int(MAINPAGE.screen_height/74)}', width=f'{int(MAINPAGE.screen_width/35)}')
        purpose.grid(row=5, column=1, pady=f'{int(MAINPAGE.screen_height/108)}')
        btn_insert = tk.Button(bottom_frame, text='Ввести данные', font=f'Arial {int(MAINPAGE.screen_height/64)}',
                                   command=lambda: self.add_equipment(equipment_name, factory_number,
                                                                      date_next_certification, certificate_number,
                                                                      purpose))
        btn_insert.grid(row=6, column=1)
        btn_update = tk.Button(bottom_frame, text='Изменить', font=f'Arial {int(MAINPAGE.screen_height/64)}',
                                   command=lambda: self.update_equipment(equipment_id, equipment_name, factory_number,
                                                                         date_next_certification, certificate_number,
                                                                         purpose))
        btn_update.grid(row=4, column=4)
        self.equipment = []

    # Сотрудники по отделам

    def get_data_into_table_staff(self):
        select_staff = """SELECT * FROM staff"""
        Database.cursor.execute(select_staff)
        search_staff = Database.cursor.fetchall()
        self.staff = search_staff
    def delete_staff(self, id: tk.Entry):
        id = int(id.get())
        delete_staff = """DELETE FROM staff where id = ?"""
        Database.cursor.execute(delete_staff, (id,))
        Database.db.commit()
        self.table_staff()
    def update_staff(self, id: tk.Entry, department: tk.Entry, staff: tk.Entry):
        id = int(id.get())
        department = str(department.get())
        staff = str(staff.get())
        new_data = (department, staff, id)
        update_data_into_table_staff = """UPDATE staff SET department = ?, staff = ? where id = ?"""
        Database.cursor.execute(update_data_into_table_staff, new_data)
        self.table_staff()
    def add_staff(self, department: tk.Entry, staff: tk.Entry):
        department = str(department.get())
        staff = str(staff.get())
        if (len(department) > 0 and len(staff) > 0):
            new_staff = (department, staff)
            insert_data_into_table_staff = """INSERT INTO staff (department, staff) VALUES (?, ?);"""
            Database.cursor.execute(insert_data_into_table_staff, new_staff)
            Database.db.commit()
        self.table_staff()
    def table_staff(self):
        [child.destroy() for child in self.win.winfo_children()]
        self.get_data_into_table_staff()
        self.create_menubar()
        top_frame = tk.Frame(self.win, bg='grey')
        bottom_frame = tk.Frame(self.win)
        top_frame.grid(row=0, column=0, sticky="news")
        bottom_frame.grid(row=1, column=0, sticky="news")
        MAINPAGE.style.theme_use("clam")
        MAINPAGE.style.configure('Treeview', background='grey', foreground='white', fieldbackground='grey',
                                 sticky='nsew',
                                 rowheight=f'{int(MAINPAGE.screen_height / 30)}')
        heads = ['№', 'Отделение', 'Сотрудники']
        table = ttk.Treeview(top_frame, show='headings', columns=heads,
                             height=f'{int(MAINPAGE.screen_height / 80)}')
        for header in heads:
            table.heading(header, text=header, anchor='s')
            table.column(header, minwidth=40, anchor='w')
        for row in self.staff:
            table.insert('', tk.END, values=row)
        table.column(0, stretch=False, width=f"{int(MAINPAGE.screen_width / 24)}")
        table.column(1, stretch=False, width=f"{int(MAINPAGE.screen_width / 4.8)}")
        table.column(2, stretch=False, width=f"{int(MAINPAGE.screen_width / 1.35)}")
        scroll_pane = ttk.Scrollbar(top_frame, command=table.yview)
        table.configure(yscrollcommand=scroll_pane.set)
        scroll_pane.pack(side=tk.RIGHT, fill=tk.BOTH)
        table.pack(expand=tk.YES, fill=tk.BOTH)
        self.staff = []
        tk.Label(bottom_frame, text='Удаление:', font=f'Arial {int(MAINPAGE.screen_height / 60)}').grid(
            row=0, column=4, pady=f'{int(MAINPAGE.screen_height / 108)}')
        tk.Label(bottom_frame, text='Порядковый номер:', font=f'Arial {int(MAINPAGE.screen_height / 74)}').grid(row=1,
                                                                                                             column=2)
        id = tk.Entry(bottom_frame, font=f'Arial {int(MAINPAGE.screen_height / 74)}',
                                width=f'{int(MAINPAGE.screen_width / 55)}')
        id.grid(row=1, column=4)
        btn_delete_staff = tk.Button(bottom_frame, text='УДАЛИТЬ',
                                         font=f'Arial {int(MAINPAGE.screen_height / 64)}',
                                         command=lambda: self.delete_staff(id))
        btn_delete_staff.grid(row=2, column=4)
        tk.Label(bottom_frame, text='Создание новой записи:', font=f'Arial {int(MAINPAGE.screen_height / 60)}').grid(
            row=0, column=1, pady=f'{int(MAINPAGE.screen_height / 108)}')
        tk.Label(bottom_frame, text='Отделение:',
                 font=f'Arial {int(MAINPAGE.screen_height / 74)}').grid(row=1, column=0)
        department = tk.Entry(bottom_frame, font=f'Arial {int(MAINPAGE.screen_height / 74)}',
                                  width=f'{int(MAINPAGE.screen_width / 35)}')
        department.grid(row=1, column=1, pady=f'{int(MAINPAGE.screen_height / 108)}',
                            padx=f'{int(MAINPAGE.screen_width / 192)}')
        tk.Label(bottom_frame, text='Сотрудники:', font=f'Arial {int(MAINPAGE.screen_height / 74)}').grid(
            row=2, column=0, pady=f'{int(MAINPAGE.screen_height / 108)}')
        staff = tk.Entry(bottom_frame, font=f'Arial {int(MAINPAGE.screen_height / 74)}',
                                  width=f'{int(MAINPAGE.screen_width / 35)}')
        staff.grid(row=2, column=1, pady=f'{int(MAINPAGE.screen_height / 108)}')
        btn_insert = tk.Button(bottom_frame, text='Ввести данные', font=f'Arial {int(MAINPAGE.screen_height / 64)}',
                               command=lambda: self.add_staff(department, staff))
        btn_insert.grid(row=3, column=1)
        btn_update = tk.Button(bottom_frame, text='Изменить', font=f'Arial {int(MAINPAGE.screen_height / 64)}',
                               command=lambda: self.update_staff(id, department, staff))
        btn_update.grid(row=4, column=4)
        self.staff = []

    # ГОСТЫ

    def get_data_into_table_gosts(self):
        select_gosts = """SELECT * FROM gosts"""
        Database.cursor.execute(select_gosts)
        search_gosts = Database.cursor.fetchall()
        self.gosts = search_gosts
        
    def delete_gost(self, gost_id: tk.Entry):
        gost_id = int(gost_id.get())
        delete_gost = """DELETE FROM gosts where id = ?"""
        Database.cursor.execute(delete_gost, (gost_id, ))
        Database.db.commit()
        self.table_gosts()

    def add_gost(self, gost_name: tk.Entry, parameter: tk.Entry, purpose: tk.Entry):
        gost_name = str(gost_name.get())
        parameter = str(parameter.get())
        purpose = str(purpose.get())
        if len(gost_name) > 0 and len(parameter) > 0 and len(purpose) > 0:
            new_gost = (gost_name, parameter, purpose)
            insert_data_into_table_gosts = """INSERT INTO gosts (gost_name, parameter, purpose) VALUES (?, ?, ?);"""
            Database.cursor.execute(insert_data_into_table_gosts, new_gost)
            Database.db.commit()
        self.table_gosts()

    def table_gosts(self):
        [child.destroy() for child in self.win.winfo_children()]
        self.get_data_into_table_gosts()
        self.create_menubar()
        top_frame = tk.Frame(self.win, bg='grey')
        top_frame.grid(row=0, column=0, sticky="news")
        bottom_frame = tk.Frame(self.win)
        bottom_frame.grid(row=1, column=0, sticky="news")
        MAINPAGE.style.theme_use("clam")
        MAINPAGE.style.configure('Treeview', background='grey', foreground='white', fieldbackground='grey',
                                 rowheight=f'{int(MAINPAGE.screen_height/30)}', sticky='nsew')
        heads = ['№', 'Название ГОСТА', 'Показатель', 'Назначение']
        table = ttk.Treeview(top_frame, show='headings', columns=heads, height=f'{int(MAINPAGE.screen_height/80)}')
        for header in heads:
            table.heading(header, text=header, anchor='s')
            table.column(header, anchor='w')
        for row in self.gosts:
            table.insert('', tk.END, values=row)
        table.column(0, stretch=False, width=f"{int(MAINPAGE.screen_width/24)}")
        table.column(1, stretch=False, width=f"{int(MAINPAGE.screen_width/1.4)}")
        table.column(2, stretch=False, width=f"{int(MAINPAGE.screen_width/7.6)}")
        table.column(3, stretch=False, width=f"{int(MAINPAGE.screen_width/7.6)}")
        scroll_pane = ttk.Scrollbar(top_frame, command=table.yview)
        table.configure(yscrollcommand=scroll_pane.set)
        scroll_pane.pack(side=tk.RIGHT, fill=tk.BOTH)
        table.pack(expand=tk.YES, fill=tk.BOTH)
        self.gosts = []
        tk.Label(bottom_frame, text='Удаление ГОСТа:', font=f'Arial {int(MAINPAGE.screen_height/49)}').grid(row=0, column=4, pady=f'{int(MAINPAGE.screen_height/108)}')
        tk.Label(bottom_frame, text='Номер ГОСТа:', font=f'Arial {int(MAINPAGE.screen_height/54)}').grid(row=1, column=2)
        gost_id = tk.Entry(bottom_frame, font=f'Arial {int(MAINPAGE.screen_height/54)}', width=f'{int(MAINPAGE.screen_width/55)}')
        gost_id.grid(row=1, column=4)
        btn_delete_gost = tk.Button(bottom_frame, text='УДАЛИТЬ', font=f'Arial {int(MAINPAGE.screen_height/54)}',
                                   command=lambda: self.delete_gost(gost_id))
        btn_delete_gost.grid(row=2, column=4)
        tk.Label(bottom_frame, text='Добавление ГОСТа:', font=f'Arial {int(MAINPAGE.screen_height/49)}').grid(row=0, column=1, pady=f'{int(MAINPAGE.screen_height/108)}')
        tk.Label(bottom_frame, text='Название ГОСТа:', font=f'Arial {int(MAINPAGE.screen_height/54)}').grid(row=1, column=0)
        gost_name = tk.Entry(bottom_frame, font=f'Arial {int(MAINPAGE.screen_height/54)}', width=f'{int(MAINPAGE.screen_width/48)}')
        gost_name.grid(row=1, column=1, pady=f'{int(MAINPAGE.screen_height/108)}', padx=f'{int(MAINPAGE.screen_width/192)}')
        tk.Label(bottom_frame, text='Показатель:', font=f'Arial {int(MAINPAGE.screen_height/54)}').grid(row=2, column=0, pady=f'{int(MAINPAGE.screen_height/108)}')
        parameter = tk.Entry(bottom_frame, font=f'Arial {int(MAINPAGE.screen_height/54)}', width=f'{int(MAINPAGE.screen_width/48)}')
        parameter.grid(row=2, column=1, pady=f'{int(MAINPAGE.screen_height/108)}')
        tk.Label(bottom_frame, text='Назначение', font=f'Arial {int(MAINPAGE.screen_height/54)}').grid(row=3, column=0, pady=f'{int(MAINPAGE.screen_height/108)}')
        purpose = tk.Entry(bottom_frame, font=f'Arial {int(MAINPAGE.screen_height/54)}', width=f'{int(MAINPAGE.screen_width/48)}')
        purpose.grid(row=3, column=1, pady=f'{int(MAINPAGE.screen_height/108)}')
        btn_insert_one = tk.Button(bottom_frame, text='Ввести данные', font=f'Arial {int(MAINPAGE.screen_height/54)}',
                                   command=lambda: self.add_gost(gost_name, parameter, purpose))
        btn_insert_one.grid(row=4, column=1)

    # Реквизиты учреждения

    def select_requisites(self):
        select_requisites = """SELECT * FROM requisites"""
        Database.cursor.execute(select_requisites)
        requisites = Database.cursor.fetchone()
        requisites_in_table = list()
        for requisite in requisites:
            requisites_in_table.append(requisite)
        self.requisites_in_db = requisites_in_table
    def reload_requisites(self):
        self.select_requisites()
        self.create_menubar()
        self.requisites()

    def insert_data_into_table_requisites(self, institution: tk.Entry, address: tk.Entry, accredited: tk.Entry,
                                          accreditation_certificate: tk.Entry, laboratory: tk.Entry,
                                          laboratory_phone: tk.Entry):
        institution = str(institution.get())
        address = str(address.get())
        accredited = str(accredited.get())
        accreditation_certificate = str(accreditation_certificate.get())
        laboratory = str(laboratory.get())
        laboratory_phone = str(laboratory_phone.get())
        new_requisites = (institution, address, accredited, accreditation_certificate, laboratory, laboratory_phone)
        if len(self.requisites_in_db) == 0:
            insert_data_into_table_requisites = """  INSERT INTO requisites (institution, address, accredited, 
            accreditationCertificate, laboratory, laboratoryPhone) VALUES (?, ?, ?, ?, ?, ?);"""
            Database.cursor.execute(insert_data_into_table_requisites, new_requisites)
        else:
            update_data_into_requisites = """
                            UPDATE requisites SET institution = ?, address = ?, accredited = ?, 
                            accreditationCertificate = ?, laboratory = ?, laboratoryPhone = ?"""
            Database.cursor.execute(update_data_into_requisites, new_requisites)
        Database.db.commit()
        self.reload_requisites()

    def requisites(self):
        [child.destroy() for child in self.win.winfo_children()]
        self.create_menubar()
        win_requisites = tk.Toplevel(MAINPAGE.win)
        win_requisites.wm_title('Реквизиты учреждения и структурного подразделения')
        frame_width = int(f"{int(MAINPAGE.screen_width/1.15)}")
        win_requisites.geometry(f"{int(frame_width)}x{int(MAINPAGE.screen_height/2.2)}+{int((int(MAINPAGE.screen_width)-int(MAINPAGE.screen_width/1.15))/2)}+{int((int(MAINPAGE.screen_height)-int(MAINPAGE.screen_height/2.2))/3)}")
        tk.Label(win_requisites, text='Наименование учреждения:', font=f'Arial {int(MAINPAGE.screen_height/55)}',
                 width=f'{int(frame_width/70)}').grid(row=0, column=0)
        institution = tk.Entry(win_requisites, font=f'Arial {int(MAINPAGE.screen_height/55)}', width=f'{int(frame_width/18)}')
        institution.insert(0, self.requisites_in_db[1])
        institution.grid(row=0, column=1, pady=f'{int(MAINPAGE.screen_height/54)}')
        tk.Label(win_requisites, text='Адрес учреждения:', font=f'Arial {int(MAINPAGE.screen_height/55)}',
                 width=f'{int(frame_width/70)}').grid(row=1, column=0)
        address = tk.Entry(win_requisites, font=f'Arial {int(MAINPAGE.screen_height/55)}', width=f'{int(frame_width/18)}')
        address.grid(row=1, column=1, pady=f'{int(MAINPAGE.screen_height/54)}')
        address.insert(1, self.requisites_in_db[2])
        tk.Label(win_requisites, text='Аккредитован:', font=f'Arial {int(MAINPAGE.screen_height/55)}',
                 width=f'{int(frame_width/70)}').grid(row=2, column=0)
        accredited = tk.Entry(win_requisites, font=f'Arial {int(MAINPAGE.screen_height/55)}', width=f'{int(frame_width/18)}')
        accredited.grid(row=2, column=1, pady=f'{int(MAINPAGE.screen_height/54)}')
        accredited.insert(2, self.requisites_in_db[3])
        tk.Label(win_requisites, text='Аттестат аккредитации:', font=f'Arial {int(MAINPAGE.screen_height/55)}',
                 width=f'{int(frame_width/70)}').grid(row=3, column=0)
        accreditation_certificate = tk.Entry(win_requisites, font=f'Arial {int(MAINPAGE.screen_height/55)}', width=f'{int(frame_width/18)}')
        accreditation_certificate.grid(row=3, column=1, padx=f'{int(MAINPAGE.screen_width/396)}', pady=f'{int(MAINPAGE.screen_height/54)}')
        accreditation_certificate.insert(3, self.requisites_in_db[4])
        tk.Label(win_requisites, text='Лаборатория:', font=f'Arial {int(MAINPAGE.screen_height/55)}',
                 width=f'{int(frame_width/70)}').grid(row=4, column=0)
        laboratory = tk.Entry(win_requisites, font=f'Arial {int(MAINPAGE.screen_height/55)}', width=f'{int(frame_width/18)}')
        laboratory.grid(row=4, column=1, pady=f'{int(MAINPAGE.screen_height/54)}')
        laboratory.insert(4, self.requisites_in_db[5])
        tk.Label(win_requisites, text='Телефон лаборатории:', font=f'Arial {int(MAINPAGE.screen_height/55)}',
                 width=f'{int(frame_width/70)}').grid(row=5, column=0)
        laboratory_phone = tk.Entry(win_requisites, font=f'Arial {int(MAINPAGE.screen_height/55)}', width=f'{int(frame_width/18)}')
        laboratory_phone.grid(row=5, column=1, pady=f'{int(MAINPAGE.screen_height/54)}')
        laboratory_phone.insert(5, self.requisites_in_db[6])
        btn = tk.Button(win_requisites, text='Изменить', font=f'Arial {int(MAINPAGE.screen_height/55)}',
                        command=lambda: self.insert_data_into_table_requisites(institution, address,
                                                                               accredited, accreditation_certificate,
                                                                               laboratory, laboratory_phone))
        btn.grid(row=6, column=1)

    # Утверждающий протокол

    def insert_data_into_table_statement(self, approver_position: tk.Entry, name_of_the_approver: tk.Entry):
        approver_position = str(approver_position.get())
        name_of_the_approver = str(name_of_the_approver.get())
        new_statement = (approver_position, name_of_the_approver)
        if len(self.statement_in_db) == 0:
            insert_data_into_table_statement = """  INSERT INTO statement (approverPosition, nameOfTheApprover) 
            VALUES (?, ?);"""
            Database.cursor.execute(insert_data_into_table_statement, new_statement)
        else:
            update_data_into_statement = """
                            UPDATE statement SET approverPosition = ?, nameOfTheApprover = ?"""
            Database.cursor.execute(update_data_into_statement, new_statement)
        Database.db.commit()
        self.reload_statement()
    def reload_statement(self):
        self.select_statement()
        self.create_menubar()
        self.statement()

    def select_statement(self):
        select_statement = """SELECT * FROM statement"""
        Database.cursor.execute(select_statement)
        statement = Database.cursor.fetchone()
        statement_in_table = list()
        for data in statement:
            statement_in_table.append(data)
        self.statement_in_db = statement_in_table

    def statement(self):
        [child.destroy() for child in self.win.winfo_children()]
        self.create_menubar()
        self.select_statement()
        win_statement = tk.Toplevel(MAINPAGE.win)
        win_statement.wm_title('Утверждающий протокол')
        win_statement.geometry(f"{int(MAINPAGE.screen_width/2)}x{int(MAINPAGE.screen_height/4)}+{int(MAINPAGE.screen_width/4)}+{int(MAINPAGE.screen_height/3)}")
        tk.Label(win_statement, text='Должность утверждающего:', font=f'Arial {int(MAINPAGE.screen_height/41)}').grid(row=0, column=0)
        approver_position = tk.Entry(win_statement, font=f'Arial {int(MAINPAGE.screen_height/41)}', width=f'{int(MAINPAGE.screen_width/75)}')
        approver_position.insert(0, self.statement_in_db[1])
        approver_position.grid(row=0, column=1, padx=f'{int(MAINPAGE.screen_width/384)}', pady=f'{int(MAINPAGE.screen_height/54)}')
        tk.Label(win_statement, text='ФИО утверждающего:', font=f'Arial {int(MAINPAGE.screen_height/41)}').grid(row=1, column=0)
        name_of_the_approver = tk.Entry(win_statement, font=f'Arial {int(MAINPAGE.screen_height/41)}', width=f'{int(MAINPAGE.screen_width/75)}')
        name_of_the_approver.grid(row=1, column=1, padx=f'{int(MAINPAGE.screen_width/384)}', pady=f'{int(MAINPAGE.screen_height/54)}')
        name_of_the_approver.insert(1, self.statement_in_db[2])
        btn = tk.Button(win_statement, text='Изменить', font=f'Arial {int(MAINPAGE.screen_height/41)}',
                        command=lambda: self.insert_data_into_table_statement(approver_position, name_of_the_approver))
        btn.grid(row=2, column=1, padx=f'{int(MAINPAGE.screen_width/96)}')

    # Поиск
    #def get_act(self, act: tk.Entry, date_from: tk.Entry, date_by: tk.Entry):
    #    act = act.get()
    #    date_from = date_from.get()
    #    date_by = date_by.get()
    #    year = date_from[-4:]
    #    select_directions = f"""SELECT * FROM directions_vb_{year} WHERE act = ? and date receiptDate BETWEEN """
    #    Database.cursor.execute(select_directions, (act,))
    #    directions = Database.cursor.fetchall()
    #    for data in directions:
    #        self.direction_in_db.append(data)
    #    print(self.direction_in_db)
    def get_act(self, act: tk.Entry, date_from: tk.Entry, date_by: tk.Entry):
        act = act.get()
        date_from = date_from.get()
        date_by = date_by.get()
        year = date_from[-4:]
        select_directions = f"""SELECT * FROM directions_vb_{year} WHERE act = ? and date receiptDate BETWEEN """
        Database.cursor.execute(select_directions, (act,))
        directions = Database.cursor.fetchall()
        for data in directions:
            self.direction_in_db.append(data)
        print(date_from)
        print(self.direction_in_db)

    def search_data(self):
        [child.destroy() for child in self.win.winfo_children()]
        self.create_menubar()
        top_frame = tk.Frame(self.win, bg='grey')
        top_frame.grid(row=0, column=0, sticky="news")
        bottom_frame = tk.Frame(self.win)
        bottom_frame.grid(row=1, column=0, sticky="news")
        MAINPAGE.style.theme_use("clam")
        MAINPAGE.style.configure('Treeview', background='grey', foreground='white', fieldbackground='grey',
                                 rowheight=f'{int(MAINPAGE.screen_height / 30)}', sticky='nsew')
        heads = ['№ Акта', 'Дата', 'Название объекта', 'Показатель', 'Количество образцов', 'количество н/с']
        table = ttk.Treeview(top_frame, show='headings', columns=heads, height=f'{int(MAINPAGE.screen_height / 80)}')
        for header in heads:
            table.heading(header, text=header, anchor='s')
            table.column(header, anchor='w')
        for row in self.gosts:
            table.insert('', tk.END, values=row)
        table.column(0, stretch=False, width=f"{int(MAINPAGE.screen_width / 24)}")
        scroll_pane = ttk.Scrollbar(top_frame, command=table.yview)
        table.configure(yscrollcommand=scroll_pane.set)
        scroll_pane.pack(side=tk.RIGHT, fill=tk.BOTH)
        table.pack(expand=tk.YES, fill=tk.BOTH)
        tk.Label(bottom_frame, text='Данные для поиска:', font=f'Arial {int(MAINPAGE.screen_height / 49)}').grid(row=0,
                                                                                                              column=2,
                                                                                                              pady=f'{int(MAINPAGE.screen_height / 108)}')
        tk.Label(bottom_frame, text='Дата с:', font=f'Arial {int(MAINPAGE.screen_height / 54)}').grid(row=1,
                                                                                                     column=0, pady=f'{int(MAINPAGE.screen_height / 108)}')
        date_from = DateEntry(bottom_frame, font=f'Arial {int(MAINPAGE.screen_height / 54)}',
                       width=f'{int(MAINPAGE.screen_width / 55)}', date_pattern='dd-mm-YYYY')
        date_from.grid(row=1, column=1, padx=10)
        tk.Label(bottom_frame, text='Дата по:', font=f'Arial {int(MAINPAGE.screen_height / 54)}').grid(row=1,
                                                                                                     column=2, pady=f'{int(MAINPAGE.screen_height / 108)}')
        date_by = DateEntry(bottom_frame, font=f'Arial {int(MAINPAGE.screen_height / 54)}',
                       width=f'{int(MAINPAGE.screen_width / 55)}', date_pattern='dd-mm-YYYY')
        date_by.grid(row=1, column=3)
        tk.Label(bottom_frame, text='Акт №:', font=f'Arial {int(MAINPAGE.screen_height / 54)}').grid(row=2,
                                                                                                           column=0)
        act = tk.Entry(bottom_frame, font=f'Arial {int(MAINPAGE.screen_height / 54)}',
                           width=f'{int(MAINPAGE.screen_width / 55)}')
        act.grid(row=2, column=1, padx=10)
        btn_search_act = tk.Button(bottom_frame, text='ПОИСК ПО НОМЕРУ АКТА', font=f'Arial {int(MAINPAGE.screen_height / 54)}',
                                    command=lambda: self.get_act(act, date_from, date_by))
        btn_search_act.grid(row=2, column=3)

    def search_by_act_number(self):
        [child.destroy() for child in self.win.winfo_children()]
        self.create_menubar()
        win_search = tk.Toplevel(MAINPAGE.win)
        win_search.wm_title('Поиск по номеру акта')
        win_search.geometry("400x200+50+200")
        tk.Label(win_search, text='Акт №:', font='20').grid(row=0, column=0)
        act = tk.Entry(win_search, font='20', width=15)
        act.grid(row=0, column=1, padx=5, pady=20)
        tk.Label(win_search, text='Дата поступления:', font='20').grid(row=1, column=0)
        receipt_date = DateEntry(win_search, font='20', width=15, date_pattern='dd-mm-YYYY')
        receipt_date.grid(row=1, column=1, pady=5)
        btn = tk.Button(win_search, text='Поиск', font='20',
                        command=lambda: self.search_data(act, receipt_date))
        btn.grid(row=2, column=1)

    # Меню
    def create_menubar(self):
        [child.destroy() for child in self.win.winfo_children()]
        menubar = tk.Menu(MAINPAGE.win)
        MAINPAGE.win.config(menu=menubar)
        registration = tk.Menu(menubar, tearoff=0)
        registration.add_command(label='Добавление нового пользователя', command=lambda: self.add_new_user())
        registration.add_command(label='Удаление пользователя', command=lambda: self.delete_user())
        registration.add_command(label='Направление внебюджет', command=lambda: self.create_direction_vb())
        menubar.add_cascade(label='Регистрация', menu=registration)
        directory = tk.Menu(menubar, tearoff=0)
        directory.add_command(label='Реквизиты учреждения', command=lambda: self.requisites())
        directory.add_command(label='Утверждение', command=lambda: self.statement())
        directory.add_command(label='ГОСТЫ', command=lambda: self.table_gosts())
        directory.add_command(label='Оборудование', command=lambda: self.table_equipment())
        directory.add_command(label='Сотрудники отделений', command=lambda: self.table_staff())
        menubar.add_cascade(label='Справочники', menu=directory)
        work_log = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label='Рабочий журнал', menu=work_log)
        work_log.add_command(label='Вода внебюджет', command=lambda: self.request('water'))
        work_log.add_command(label='БГКП внебюджет', command=lambda: self.request('bgkp'))
        work_log.add_command(label='ПКФ внебюджет', command=lambda: self.request('pkf'))
        work_log.add_command(label='Листерии внебюджет', command=lambda: self.request('listeria'))
        work_log.add_command(label='КМАФАнМ внебюджет', command=lambda: self.request('kmafanm'))
        work_log.add_command(label='Плесень и дрожжи внебюджет', command=lambda: self.request('mold_yeast'))
        work_log.add_command(label='Стафилококк внебюджет', command=lambda: self.request('staphylococcus'))
        protocol = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label='Протокол', menu=protocol)
        protocol.add_command(label='БГКП внебюджет', command=lambda: self.create_request_vb('bgkp'))
        protocol.add_command(label='ПКФ внебюджет', command=lambda: self.create_request_vb('pkf'))
        protocol.add_command(label='Листерии внебюджет', command=lambda: self.create_request_vb('listeria'))
        protocol.add_command(label='КМАФАнМ внебюджет', command=lambda: self.create_request_vb('kmafanm'))
        protocol.add_command(label='Вода внебюджет', command=lambda: self.create_request_vb('water'))
        protocol.add_command(label='Плесень, дрожжи внебюджет', command=lambda: self.create_request_vb('mold_yeast'))
        protocol.add_command(label='Стафилококк', command=lambda: self.create_request_vb('staphylococcus'))
        search = tk.Menu(menubar, tearoff=0)
        search.add_command(label='Поиск по номеру акта', command=lambda: self.search_data())
        menubar.add_cascade(label='Поиск', menu=search)
        exel = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label='Exel-журнал', menu=exel)
        exel.add_command(label='Создать Exel-журнал', command=lambda: self.request_exel_work_log())

    # Вход в программу
    def get_data_from_table_users(self, login: tk.Entry, password: tk.Entry):
        login = str(login.get())
        password = str(password.get())
        select_user = """SELECT * FROM users WHERE login = ? and password = ?"""
        Database.cursor.execute(select_user, (login, password,))
        search_user = Database.cursor.fetchall()
        for user in search_user:
            self.user = user
        if len(self.user) == 0:
            showinfo('Ошибка', 'Пользователь с такими данными не зарегистрирован')
            self.registration_form()
        else:
            self.create_menubar()
    def registration_form(self):
        central_frame = tk.Frame(MAINPAGE.win, bg='grey')
        central_frame.place(x=int(MAINPAGE.screen_width/2-MAINPAGE.screen_height/4), y=int(MAINPAGE.screen_height/2-MAINPAGE.screen_height/7))
        tk.Label(central_frame, text='Логин', font=f'Arial {int(MAINPAGE.screen_height/50)}', background='grey',
                 padx=f'{int(MAINPAGE.screen_width/132)}', pady=f'{int(MAINPAGE.screen_height/72)}', ).grid(row=0, column=0, sticky='nsew')
        login = tk.Entry(central_frame, font=f'Arial {int(MAINPAGE.screen_height/50)}')
        login.grid(row=0, column=1, padx=f'{int(MAINPAGE.screen_width/132)}', pady=f'{int(MAINPAGE.screen_height/72)}', sticky='nsew')
        tk.Label(central_frame, text='Пароль', font=f'Arial {int(MAINPAGE.screen_height/50)}', background='grey', padx=f'{int(MAINPAGE.screen_width/132)}',
                 pady=f'{int(MAINPAGE.screen_height/108)}').grid(row=1, column=0, sticky='nsew')
        password = tk.Entry(central_frame, font=f'Arial {int(MAINPAGE.screen_height/50)}', show='*')
        password.grid(row=1, column=1, padx=f'{int(MAINPAGE.screen_width/132)}', pady=f'{int(MAINPAGE.screen_height/108)}', sticky='nsew')
        tk.Button(central_frame, text='ВОЙТИ', font=f'Arial {int(MAINPAGE.screen_height/50)}', borderwidth=f'{int(MAINPAGE.screen_width/396)}',
                  command=lambda: self.get_data_from_table_users(login, password)).grid(row=2, column=1, pady=f'{int(MAINPAGE.screen_height/108)}', rowspan=2)

    def start(self):
        self.registration_form()
        self.select_requisites()
        self.win.mainloop()


programm = MAINPAGE()
programm.start()