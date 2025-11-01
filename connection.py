import sqlite3 as sql
from datetime import date
import os

year = str(date.today().year)
# os.chdir('D:\\Новая папка')
folders = ['ПРОТОКОЛЫ БГКП', 'ПРОТОКОЛЫ ПКФ', 'ПРОТОКОЛЫ ЛИСТЕРИИ', 'ПРОТОКОЛЫ КМАФАнМ', 'ПРОТОКОЛЫ ВОДА',
           'ПРОТОКОЛЫ ПЛЕСЕНЬ, ДРОЖЖИ', 'ПРОТОКОЛЫ СТАФИЛОКОКК']
for folder in folders:
    if os.path.exists(year + ' ' + folder) == False:
        os.mkdir(year + ' ' + folder)

class Database:
    db = sql.connect('database.db')
    cursor = db.cursor()

    def __init__(self):
        super(Database, self).__init__()

    def create_database(self):
        create_table_users = ("""CREATE TABLE IF NOT EXISTS users(id INTEGER NOT NULL PRIMARY KEY AUTOINCREMENT,
			user TEXT,
			post TEXT,
			login TEXT,
			password TEXT
			);
		""")
        create_table_requisites = ("""CREATE TABLE IF NOT EXISTS requisites(id INTEGER NOT NULL PRIMARY KEY AUTOINCREMENT, 
			institution TEXT,
			address TEXT,
			accredited TEXT,
			accreditationCertificate TEXT,
			laboratory TEXT,
			laboratoryPhone TEXT
			);
		""")
        create_table_statement = ("""CREATE TABLE IF NOT EXISTS statement(id INTEGER NOT NULL PRIMARY KEY AUTOINCREMENT,
			approverPosition TEXT,
			nameOfTheApprover TEXT
			);
		""")
        create_table_direction_vb = (f"""CREATE TABLE IF NOT EXISTS directions_vb_{year}(id INTEGER NOT NULL PRIMARY KEY AUTOINCREMENT,
			act TEXT, 
			receiptDate TEXT, 
			customer TEXT, 
			selector TEXT, 
			present TEXT, 
			arrivalOfSamples TEXT, 
			startOfTesting TEXT, 
			additionalInformation TEXT
			);
		""")
        create_table_staff = ("""CREATE TABLE IF NOT EXISTS staff(id INTEGER NOT NULL PRIMARY KEY AUTOINCREMENT,
            department TEXT, 
            staff TEXT
            );
        """)
        create_table_equipment = ("""CREATE TABLE IF NOT EXISTS equipment(id INTEGER NOT NULL PRIMARY KEY AUTOINCREMENT,
        	equipment_name TEXT, 
        	factory_number TEXT, 
        	date_next_certification TEXT,
        	certificate_number TEXT,
        	purpose TEXT
        	);
        """)
        create_table_gosts = ("""CREATE TABLE IF NOT EXISTS gosts(id INTEGER NOT NULL PRIMARY KEY AUTOINCREMENT,
        	gost_name TEXT, 
        	parameter TEXT, 
        	purpose TEXT
        	);
        """)
        create_table_water_vb = (f"""CREATE TABLE IF NOT EXISTS water_vb_{year}(id INTEGER NOT NULL PRIMARY KEY AUTOINCREMENT,
			identificationNumber TEXT,
			sample_name TEXT,
			act INTEGER,
			placeOfSelection TEXT,
			start_of_testing TEXT,
			feldsher TEXT,
			doctor TEXT,
			endDate TEXT,
			OMCH_1 TEXT,
			OMCH_2 TEXT,
			OMCH_result TEXT,
			OKB_1 TEXT,
			OKB_2 TEXT,
			OKB_3 TEXT,
			OKB_result TEXT,
			TKB_1 TEXT,
			TKB_2 TEXT,
			TKB_3 TEXT,
			TKB_result TEXT
			);
		""")
        create_table_kmafanm_vb = (f"""CREATE TABLE IF NOT EXISTS kmafanm_vb_{year}(id INTEGER NOT NULL PRIMARY KEY AUTOINCREMENT,
			identificationNumber INTEGER,
			sample_name TEXT,
			act INTEGER,
			placeOfSelection TEXT,
			selection_point TEXT,
			feldsher TEXT,
			doctor TEXT,
			endDate TEXT,
			result TEXT,
			accumulation_medium TEXT,
			MPA TEXT
			);
		""")
        create_table_bgkp_vb = (f"""CREATE TABLE IF NOT EXISTS bgkp_vb_{year}(id INTEGER NOT NULL PRIMARY KEY AUTOINCREMENT,
			identificationNumber INTEGER,
			sample_name TEXT,
			act INTEGER,
			placeOfSelection TEXT,
			selection_point TEXT,
			feldsher TEXT,
			doctor TEXT,
			endDate TEXT,
			result TEXT,
			KODA_Kessler TEXT,
			ENDO TEXT,
			identification TEXT
			);
		""")
        create_table_staphylococcus_vb = (f"""CREATE TABLE IF NOT EXISTS staphylococcus_vb_{year}(id INTEGER NOT NULL PRIMARY KEY AUTOINCREMENT,
        	identificationNumber TEXT,
        	sample_name TEXT,
        	act INTEGER,
			placeOfSelection TEXT,
			selection_point TEXT,
			feldsher TEXT,
			doctor TEXT,
			endDate TEXT,
			result TEXT,
        	salt_broth TEXT,
        	GSA TEXT,
        	plasma_mannitol TEXT
        	);
        """)
        create_table_pkf_vb = (f"""CREATE TABLE IF NOT EXISTS pkf_vb_{year}(id INTEGER NOT NULL PRIMARY KEY AUTOINCREMENT,
        	identificationNumber INTEGER,
        	sample_name TEXT,
        	act INTEGER,
        	placeOfSelection TEXT,
        	selection_point TEXT,
        	feldsher TEXT,
			doctor TEXT,
			endDate TEXT,
			result TEXT,
        	ZPV TEXT,
        	selenite TEXT,
        	VSAK_Ploskireva_ENDO TEXT,
        	identification TEXT
        	);
        """)
        create_table_Listeria_vb = (f"""CREATE TABLE IF NOT EXISTS Listeria_vb_{year}(id INTEGER NOT NULL PRIMARY KEY AUTOINCREMENT,
            identificationNumber INTEGER,
            sample_name TEXT,
            act INTEGER,
            placeOfSelection TEXT,
            selection_point TEXT,
            feldsher TEXT,
            doctor TEXT,
            endDate TEXT,
            result TEXT,
            frazer_1 TEXT,
            palcam_1 TEXT,
            ALOE_1 TEXT,
            frazer_2 TEXT,
            palcam_2 TEXT,
            ALOE_2 TEXT,
            identification TEXT
            );
        """)
        create_table_mold_yeast_vb = (f"""CREATE TABLE IF NOT EXISTS mold_yeast_vb_{year}(id INTEGER NOT NULL PRIMARY KEY AUTOINCREMENT,
            identificationNumber INTEGER,
            sample_name TEXT,
            act INTEGER,
            placeOfSelection TEXT,
            identification TEXT,
            feldsher TEXT,
            doctor TEXT,
            endDate TEXT,
            result TEXT,
            broth_saburo TEXT,
            agar_saburo TEXT
            );
        """)
        create_table_water_b = ("""CREATE TABLE IF NOT EXISTS water_b(id INTEGER NOT NULL PRIMARY KEY AUTOINCREMENT,
			act INTEGER,
			identificationNumber TEXT,
			sample_name TEXT,
			OMCH_1 TEXT,
			OMCH_2 TEXT,
			OKB_1 TEXT,
			OKB_2 TEXT,
			OKB_3 TEXT,
			TKB_1 TEXT,
			TKB_2 TEXT,
			TKB_3 TEXT,
			result TEXT
			);
		""")
        Database.cursor.execute(create_table_users)
        Database.cursor.execute(create_table_requisites)
        Database.cursor.execute(create_table_statement)
        Database.cursor.execute(create_table_gosts)
        Database.cursor.execute(create_table_staff)
        Database.cursor.execute(create_table_equipment)
        Database.cursor.execute(create_table_direction_vb)
        Database.cursor.execute(create_table_water_vb)
        Database.cursor.execute(create_table_kmafanm_vb)
        Database.cursor.execute(create_table_bgkp_vb)
        Database.cursor.execute(create_table_staphylococcus_vb)
        Database.cursor.execute(create_table_pkf_vb)
        Database.cursor.execute(create_table_Listeria_vb)
        Database.cursor.execute(create_table_mold_yeast_vb)
        Database.cursor.execute(create_table_water_b)


database = Database()
database.create_database()
