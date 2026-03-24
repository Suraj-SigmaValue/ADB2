# --- MASTER SCRIPT ---
import os
import ast
import json
import pandas as pd
from sqlalchemy import create_engine, inspect, text
from dotenv import load_dotenv

# Load environment variables
load_dotenv()

# Database Configuration from environment variables
DB_HOST = os.getenv("DB_HOST", "localhost")
DB_PORT = os.getenv("DB_PORT", "5432")
DB_NAME = os.getenv("DB_NAME", "postgres")
DB_USER = os.getenv("DB_USER", "postgres")
DB_PASSWORD = os.getenv("DB_PASSWORD", "1234")
SAVE_TO_DB_FLAG = os.getenv("SAVE_TO_DB", "true").lower() == "true"

# Construct connection URL
DATABASE_URL = f"postgresql://{DB_USER}:{DB_PASSWORD}@{DB_HOST}:{DB_PORT}/{DB_NAME}"
engine = create_engine(DATABASE_URL)

inspector = inspect(engine)
tables = inspector.get_table_names()
print("Available tables:", tables)

def select_cities(engine):
    """Interactively select cities from the database."""
    with engine.connect() as conn:
        res = conn.execute(text("SELECT DISTINCT city FROM property_transaction_db2")).fetchall()
        available_cities = sorted([r[0] for r in res if r[0]])
    
    if not available_cities:
        print("No cities found in property_transaction_db2.")
        return []

    print("\n" + "="*50)
    print("  CITY SELECTION")
    print("="*50)
    print("Available cities:")
    for i, city in enumerate(available_cities, 1):
        print(f"  {i}. {city}")
    print(f"  {len(available_cities) + 1}. ALL cities")
    print("="*50)
    
    choice = input(f"Enter city numbers separated by commas (e.g. 1,3) or press Enter for ALL:\nYour choice: ").strip()
    
    if not choice or str(len(available_cities) + 1) in choice.split(','):
        print("Selected: ALL cities")
        return [] # Empty list means ALL
    
    try:
        indices = [int(i.strip()) - 1 for i in choice.split(',')]
        selected = [available_cities[i] for i in indices if 0 <= i < len(available_cities)]
        print(f"Selected: {', '.join(selected)}")
        return selected
    except (ValueError, IndexError):
        print("Invalid selection. Defaulting to ALL cities.")
        return []

# Dynamic City Selection
SELECTED_CITIES = select_cities(engine)

# Inspect schemas for mapping
with engine.connect() as conn:
    for tbl in ['city', 'location']:
        if tbl in tables:
            df_check = pd.read_sql(text(f"SELECT * FROM {tbl} LIMIT 1"), con=conn)
            print(f"\nColumns in {tbl}:", df_check.columns.tolist())

with engine.connect() as conn:
    print("Loading data from property_transaction_db2...")
    if SELECTED_CITIES:
        # Filtered load
        query = text("SELECT * FROM property_transaction_db2 WHERE city IN :cities")
        INPUT_GRAND_EXCEL = pd.read_sql(query, con=conn, params={"cities": tuple(SELECTED_CITIES)}).head(2000)
    else:
        # Load all
        INPUT_GRAND_EXCEL = pd.read_sql_table('property_transaction_db2', con=conn)
    
    print(f"Loaded {len(INPUT_GRAND_EXCEL)} rows from database.")
#     print(INPUT_GRAND_EXCEL.columns.tolist())
# print(INPUT_GRAND_EXCEL.head())
# print(INPUT_GRAND_EXCEL.columns.tolist())

# --- MASTER SCRIPT ---
import os
# Since we're reading from DB, set prefix manually
INPUT_PREFIX = "ADB2"   # Using 'combined' for multi-city data
# ──────────────────────────────────────────────────────────────
#  CONFIGURATION  ← change the input file name only here
# ──────────────────────────────────────────────────────────────
# INPUT_GRAND_EXCEL = r"C:\Users\user\Downloads\DB2_pmt_merged.xlsx"

# Derive a short city/dataset prefix from the input filename
# e.g.  "mumbai RERA GRAND EXCEL VERSION 3.3.xlsx"  →  "mumbai"
# _input_stem = os.path.splitext(os.path.basename(INPUT_GRAND_EXCEL))[0]  # without extension
# INPUT_PREFIX = _input_stem.split()[0]   # first word, e.g. "mumbai"

# Single output folder - created automatically if it doesn't exist
OUTPUT_DIR = "Output"
os.makedirs(OUTPUT_DIR, exist_ok=True)

def out(filename):
    """Return full path inside OUTPUT_DIR, prefixing with INPUT_PREFIX."""
    return os.path.join(OUTPUT_DIR, f"{INPUT_PREFIX}_{filename}")

print('Starting the master script...')
print(f'Input prefix : {INPUT_PREFIX!r}')
print(f'All outputs  -> {os.path.abspath(OUTPUT_DIR)}')
# ──────────────────────────────────────────────────────────────
#  CONFIGURATION  ← change the input file name only here
# # ──────────────────────────────────────────────────────────────
# INPUT_GRAND_EXCEL = r"D:\vs_project_search_engine\master\input\Sample_db2.xlsx"

# # Derive a short city/dataset prefix from the input filename
# # e.g.  "mumbai RERA GRAND EXCEL VERSION 3.3.xlsx"  →  "mumbai"
# _input_stem = os.path.splitext(os.path.basename(INPUT_GRAND_EXCEL))[0]  # without extension
# INPUT_PREFIX = _input_stem.split()[0]   # first word, e.g. "mumbai"

# # Single output folder - created automatically if it doesn't exist
# OUTPUT_DIR = "Output"
# os.makedirs(OUTPUT_DIR, exist_ok=True)

# def out(filename):
#     """Return full path inside OUTPUT_DIR, prefixing with INPUT_PREFIX."""
#     return os.path.join(OUTPUT_DIR, f"{INPUT_PREFIX}_{filename}")

# print('Starting the master script...')
# print(f'Input prefix : {INPUT_PREFIX!r}')
# print(f'All outputs  -> {os.path.abspath(OUTPUT_DIR)}')


# =========================================
# --- FROM adb2_phase_wise_info.py ---
# =========================================

import pandas as pd
from datetime import datetime
import ast
import re
from dateutil.relativedelta import relativedelta
import warnings
warnings.filterwarnings('ignore')

rera_grand = INPUT_GRAND_EXCEL.copy()
rera_keywords = pd.read_excel(r"D:\Adb1_code\DB_ADB\ADB1\Required_Excels\RERA_All_Keywords_BHK_Prop_Type.xlsx")

def rera(rera_grand, rera_keywords):
    # Update rera_location
    rera_grand['rera_project'] = rera_grand['rera_project'].str.title().str.strip()
    rera_grand['organization_individual'] = rera_grand['organization_individual'].str.title().str.strip()
    rera_grand['rera_location'] = rera_grand['rera_location'].str.title().str.strip()
  
    for i, value in rera_grand.iterrows():
        proj = value['rera_project'].split("\n")
        proj = [j.strip() for j in proj]
        loc = value['rera_location']
        org = eval(value['organization_individual'])
        org = [j.strip() for j in org]
        lat = value['project_lat']
        lng = value['project_lng']
        city = value['city']

    rera_grand['carpet_wise_total_sold_units'] = rera_grand['carpet_wise_total_sold_units'].fillna("{}")

    count = 0
    for i, value in rera_grand.iloc[:].iterrows():
        proj = value['rera_project'].split("\n")
        count = count + len(proj)

    # explode project wrt to its org, vicinity,location, commencement, completion,sactioned floor and bhk info, and other required columns
    explode_rera = pd.DataFrame()
    removed_projects = []
    
    for i, value in rera_grand.iloc[:].iterrows():
        proj = value['rera_project'].split("\n")
        proj = [j.strip() for j in proj]
        count = len(proj)
        mod_proj = value['modified_project_name']
        index = value['index']
        org = eval(value["organization_individual"])
        
        if type(value['total_plot_project__area(sqmts)']) == str:
            plot_area = eval(value['total_plot_project__area(sqmts)'])
        else:
            plot_area = {}
            
        loc = [value['rera_location']]
        lat = [value['project_lat']]
        lng = [value['project_lng']]
        remark = value['remark']
        qcom = eval(value['project_wise_commencement_quarter_and_total_units'])
        com_date = eval(value['commencement_date'])
        city = value['city']
        city_id = value['city_id']
        loc_id = value['loc_id']
        proj_id = value['proj_id']

        try:
            bhks = eval(value['project_wise_bhk_info'])
        except:
            bhks = {}
            for b in proj:
                bhks[b] = "['["'{}'"]']"

        completion_date = eval(value['final_proposed_date_of_compeletion'])
        temp_sac_floor = value['number_of_sanctioned_floors']
        
        if pd.isna(temp_sac_floor):
            sac_floor = {}
            for m in proj:
                sac_floor[m] = ""
        elif len(list(eval(temp_sac_floor).keys())) > 0 and list(eval(temp_sac_floor).keys()) != proj:
            sac_floor = {}
            for m in proj:
                sac_floor[m] = '{}'
        else:
            sac_floor = eval(temp_sac_floor)

        try:
            ca_info = eval(value['carpet_wise_total_sold_units'])
        except:
            ca_info = {}
            for m in proj:
                ca_info[m] = "[[{}]]"
                
        grand_total = value['total_units']
        
        if ca_info == {}:
            for m in proj:
                ca_info[m] = [[]]
                
        if pd.isna(value['total_fsi']):
            fsi = {}
            for m in proj:
                fsi[m] = 0
        else:
            fsi = eval(value['total_fsi'])
            
        if pd.isna(value['total_plot_project__area(sqmts)']):
            plot_area = {}
            for m in proj:
                plot_area[m] = 0
        else:
            plot_area = eval(value['total_plot_project__area(sqmts)'])
            
        ptype = [value['project_type']]

        try:
            building_name = eval(value['building_wise_total_sold_units'])
        except:
            building_name = {}
            for m in proj:
                building_name[m] = [["{'Not Available': [0, 0]}"]]
                
        if sac_floor == {}:
            for key in proj:
                sac_floor[key] = ""

        carpet_range = eval(value['bhk_wise_ca'])

        tower_completion = eval(value['project_tower_completion_date'])

        output = {}
        current_phase = None

        # Loop through the original dictionary and group entries under each phase
        for key, values in tower_completion.items():
            # print(f'key : {key}')
            # print(f'values : {values}')
            if key in proj:
                current_phase = key
                output[current_phase] = {}
            else:
                output[current_phase][key] = values
                
        if output == {}:
            for m in proj:
                output[m] = {}

        if len(proj) == 1 and len(org) > 1:
            org = [org[0]]

        if len(proj) != len(org):
            if "[]" in remark or "Present" in remark:
                if len(proj) == 1:
                    df = pd.DataFrame()
                    df['Index'] = [index] * len(org)
                    df['rera_project'] = [mod_proj] * len(org)
                    df['rera_project_(With Phases)'] = proj
                    df['organization_individual'] = org
                    df['plot_area'] = plot_area
                    df['project_lat'] = lat * len(org)
                    df['Project_lng'] = lng * len(org)
                    df['rera_location'] = loc * len(org)
                    df['project_type'] = ptype * len(org)
                    df['Phase count'] = count
                    df['city'] = [city] * len(org)
                    df['city_id'] = [city_id] * len(org)
                    df['loc_id'] = [loc_id] * len(org)
                    df['proj_id'] = [proj_id] * len(org)

                    for k, v in qcom.items():
                        df.loc[df['rera_project_(With Phases)'] == k, 'Commencement quarter and Total'] = str(qcom[k])
                        df.loc[df['rera_project_(With Phases)'] == k, 'commencement_date'] = str(com_date[k])
                        df.loc[df['rera_project_(With Phases)'] == k, 'Completion date(As Per RERA)'] = str(completion_date[k])
                        df.loc[df['rera_project_(With Phases)'] == k, 'Number of Sanctioned Floor'] = str(sac_floor[k])
                        df.loc[df['rera_project_(With Phases)'] == k, 'carpet_area_info'] = str(carpet_range[k])
                        df.loc[df['rera_project_(With Phases)'] == k, 'BHK'] = str(bhks[k])
                        df.loc[df['rera_project_(With Phases)'] == k, 'Total FSI (sqmtr)'] = str(fsi[k])
                        df.loc[df['rera_project_(With Phases)'] == k, 'Plot Area (sqmtr)'] = str(plot_area[k])
                        df.loc[df['rera_project_(With Phases)'] == k, 'building_wise_total_sold_units'] = str(building_name[k][0][0])
                        df.loc[df['rera_project_(With Phases)'] == k, 'tower_completion'] = str(output[k])
                        df.loc[df['rera_project_(With Phases)'] == k, 'Total Building Count'] = len(output[k].keys())
                        df.loc[df['rera_project_(With Phases)'] == k, 'carpet_wise_total_sold_units'] = str(ca_info[k])
                        df.loc[df['rera_project_(With Phases)'] == k, 'grand_total'] = grand_total

                    explode_rera = pd.concat([explode_rera, df])
                else:
                    print(index)
                    print(remark)
                    print(proj, " - ", org)
                    print("\n")
            else:
                rem_proj = eval(remark.replace("was in last RERA", "").strip())
                rem_proj = [i.strip() for i in rem_proj]
                for p in rem_proj:
                    if p in proj:
                        proj.remove(p.strip())
                        removed_projects.append(p.strip())
                
                df = pd.DataFrame()
                df['Index'] = [index] * len(org)
                df['rera_project'] = [mod_proj] * len(org)
                df['rera_project_(With Phases)'] = proj
                df['organization_individual'] = org
                df['plot_area'] = plot_area
                df['project_lat'] = lat * len(org)
                df['Project_lng'] = lng * len(org)
                df['rera_location'] = loc * len(org)
                df['project_type'] = ptype * len(org)
                df['Phase count'] = count
                df['city'] = [city] * len(org)
                df['city_id'] = [city_id] * len(org)
                df['loc_id'] = [loc_id] * len(org)
                df['proj_id'] = [proj_id] * len(org)

                for k, v in qcom.items():
                    df.loc[df['rera_project_(With Phases)'] == k, 'Commencement quarter and Total'] = str(qcom[k])
                    df.loc[df['rera_project_(With Phases)'] == k, 'commencement_date'] = str(com_date[k])
                    df.loc[df['rera_project_(With Phases)'] == k, 'Completion date(As Per RERA)'] = str(completion_date[k])
                    df.loc[df['rera_project_(With Phases)'] == k, 'Number of Sanctioned Floor'] = str(sac_floor[k])
                    df.loc[df['rera_project_(With Phases)'] == k, 'carpet_area_info'] = str(carpet_range[k])
                    df.loc[df['rera_project_(With Phases)'] == k, 'BHK'] = str(bhks[k])
                    df.loc[df['rera_project_(With Phases)'] == k, 'Total FSI (sqmtr)'] = str(fsi[k])
                    df.loc[df['rera_project_(With Phases)'] == k, 'Plot Area (sqmtr)'] = str(plot_area[k])
                    df.loc[df['rera_project_(With Phases)'] == k, 'building_wise_total_sold_units'] = str(building_name[k][0][0])
                    df.loc[df['rera_project_(With Phases)'] == k, 'tower_completion'] = str(output[k])
                    df.loc[df['rera_project_(With Phases)'] == k, 'Total Building Count'] = len(output[k].keys())
                    df.loc[df['rera_project_(With Phases)'] == k, 'carpet_wise_total_sold_units'] = str(ca_info[k])
                    df.loc[df['rera_project_(With Phases)'] == k, 'grand_total'] = grand_total

                explode_rera = pd.concat([explode_rera, df])
        else:
            df = pd.DataFrame()
            df['Index'] = [index] * len(org)
            df['rera_project'] = [mod_proj] * len(org)
            df['rera_project_(With Phases)'] = proj
            df['organization_individual'] = org
            df['plot_area'] = plot_area
            df['project_lat'] = lat * len(org)
            df['Project_lng'] = lng * len(org)
            df['rera_location'] = loc * len(org)
            df['project_type'] = ptype * len(org)
            df['Phase count'] = count
            df['city'] = [city] * len(org)
            df['city_id'] = [city_id] * len(org)
            df['loc_id'] = [loc_id] * len(org)
            df['proj_id'] = [proj_id] * len(org)

            for k, v in qcom.items():
                df.loc[df['rera_project_(With Phases)'] == k, 'Commencement quarter and Total'] = str(qcom[k])
                df.loc[df['rera_project_(With Phases)'] == k, 'commencement_date'] = str(com_date[k])
                df.loc[df['rera_project_(With Phases)'] == k, 'Completion date(As Per RERA)'] = str(completion_date[k])
                df.loc[df['rera_project_(With Phases)'] == k, 'Number of Sanctioned Floor'] = str(sac_floor[k])
                df.loc[df['rera_project_(With Phases)'] == k, 'carpet_area_info'] = str(carpet_range[k])
                df.loc[df['rera_project_(With Phases)'] == k, 'BHK'] = str(bhks[k])
                df.loc[df['rera_project_(With Phases)'] == k, 'Total FSI (sqmtr)'] = str(fsi[k])
                if k in plot_area:
                    df.loc[df['rera_project_(With Phases)'] == k, 'Plot Area (sqmtr)'] = str(plot_area[k])
                df.loc[df['rera_project_(With Phases)'] == k, 'building_wise_total_sold_units'] = str(building_name[k][0][0])
                df.loc[df['rera_project_(With Phases)'] == k, 'tower_completion'] = str(output[k])
                df.loc[df['rera_project_(With Phases)'] == k, 'Total Building Count'] = len(output[k].keys())
                df.loc[df['rera_project_(With Phases)'] == k, 'carpet_wise_total_sold_units'] = str(ca_info[k])
                df.loc[df['rera_project_(With Phases)'] == k, 'grand_total'] = grand_total
                
            if len(df) != count:
                print(value['rera_project'])
                break
            explode_rera = pd.concat([explode_rera, df])

    explode_rera.reset_index(drop=True, inplace=True)

    for idx, value in explode_rera.iloc[:].iterrows():
        if type(value['BHK']) != float:
            bhk_value = value['BHK'].lower().replace(" bhk", "bhk")
            if len(eval(bhk_value)) > 1:
                update_bhk = []
                for b in eval(bhk_value):
                    for v in eval(b):
                        update_bhk.append(v)
                bhk_value = str([str(update_bhk)])

            bhk_dict = eval(eval(bhk_value)[0])

            val = []
            aggregated_data = {}

            for j in range(len(bhk_dict)):
                pairs = str(bhk_dict[j])[1:-1].split('}, ')
                pairs[-1] += '}'
                converted_data = [f"{{{pair}}}" if pair.endswith('}}') else f"{{{pair}}}" + '}' for pair in pairs][:-1]
                converted_data.append("{" + pairs[-1])
                val.extend(converted_data)

            for i in range(len(val)):
                for BHK, values in eval(f"{val[i]}").items():
                    bhk_formatted = BHK.replace('bhk', 'BHK')
                    if bhk_formatted not in aggregated_data:
                        aggregated_data[bhk_formatted] = {"total": 0, "sold": 0, 'unsold': 0, 'avg_area': 0}
                    aggregated_data[bhk_formatted]['total'] += values.get('total')
                    aggregated_data[bhk_formatted]['sold'] += values.get('sold')
                    aggregated_data[bhk_formatted]['unsold'] = aggregated_data[bhk_formatted]['total'] - aggregated_data[bhk_formatted]['sold']
                    aggregated_data[bhk_formatted]['avg_area'] += values.get('avg_area') * values.get('total')

            for key, value in aggregated_data.items():
                if value['total'] != 0:
                    value['avg_area'] = round(value['avg_area'] / value['total'], 2)
                else:
                    value['avg_area'] = round(value['avg_area'], 2)
            explode_rera.loc[idx, 'bhk_wise_total_sold'] = str(aggregated_data)

    # Total Carpet area supplied
    for idx, value in explode_rera.iloc[:].iterrows():
        bhk_info = eval(value['bhk_wise_total_sold'])
        area_supplied = 0
        area_consumed = 0
        for property_type, data in bhk_info.items():
            area_supplied += data['avg_area'] * data['total']
            area_consumed += data['avg_area'] * data['sold']
        explode_rera.loc[idx, 'Total Carpet area supplied (sqmtr)'] = area_supplied
        explode_rera.loc[idx, 'Total Carpet area consumed (sqmtr) - RERA'] = area_consumed

    # Process keywords
    rera_keywords['Keywords'] = rera_keywords['Keywords'].astype(str).str.upper().str.strip()
    rera_keywords['Final BHK'] = rera_keywords['Final BHK'].str.upper().str.strip()
    rera_keywords['Final Property Type'] = rera_keywords['Final Property Type'].str.upper().str.strip()
    
    Flat = rera_keywords[rera_keywords['Final Property Type'] == 'FLAT']['Keywords'].to_list()
    Shop = rera_keywords[rera_keywords['Final Property Type'] == 'SHOP']['Keywords'].to_list()
    Others = rera_keywords[rera_keywords['Final Property Type'] == 'OTHERS']['Keywords'].to_list()
    Office = rera_keywords[rera_keywords['Final Property Type'] == 'OFFICE']['Keywords'].to_list()

    final_list = []
    for item in rera_grand['project_wise_bhk_info'].unique():
        try:
            for i, value in eval(item).items():
                for l in value:
                    for m in eval(l):
                        final_list.extend(list(m.keys()))
        except:
            pass

    final_list = list(set(final_list))
    final_list = [i.upper() for i in final_list]
    temp_list = [i for i in final_list if i.strip() not in rera_keywords['Keywords'].unique()]

    for i in temp_list:
        print(i)

    final_list2 = []
    for i in explode_rera['bhk_wise_total_sold']:
        val = eval(i)
        for j in val.keys():
            if j not in final_list2:
                final_list2.append(j)

    final_list2 = list(set(final_list2))
    final_list2 = [i.upper() for i in final_list2]
    temp_list = [i for i in final_list2 if i.strip() not in rera_keywords['Keywords'].unique()]
    for i in temp_list:
        print(i)

    # Create property type wise columns
    for idx, value in explode_rera.iterrows():
        rera_aggregated_data = {'Flat': [0, 0], "Shop": [0, 0], 'Office': [0, 0], "Others": [0, 0]}
        bhk_info = eval(value['bhk_wise_total_sold'])
        
        if type(bhk_info) == float:
            continue
            
        for property_type, data in bhk_info.items():
            property_type_lower = str(property_type).upper().strip()
            data = eval(str(data).lower())
            
            if property_type_lower in Flat:
                rera_aggregated_data['Flat'][0] += data['total']
                rera_aggregated_data['Flat'][1] += data['sold']
            elif (property_type_lower in Shop):
                rera_aggregated_data['Shop'][0] += data['total']
                rera_aggregated_data['Shop'][1] += data['sold']
            elif property_type_lower in Office:
                rera_aggregated_data['Office'][0] += data['total']
                rera_aggregated_data['Office'][1] += data['sold']
            elif property_type_lower in Others or property_type_lower == 'NA' or property_type_lower == 'NULL' or property_type_lower == '':
                rera_aggregated_data['Others'][0] += data['total']
                rera_aggregated_data['Others'][1] += data['sold']
            else:
                try:
                    rera_aggregated_data['New_type'][0] += data['total']
                    rera_aggregated_data['New_type'][1] += data['sold']
                except:
                    print(property_type_lower)
                    continue

        for p in rera_aggregated_data.keys():
            explode_rera.loc[idx, p + ' Total'] = rera_aggregated_data[p][0]
            explode_rera.loc[idx, p + ' Sold - RERA'] = rera_aggregated_data[p][1]
            explode_rera.loc[idx, p + ' Unsold - RERA'] = rera_aggregated_data[p][0] - rera_aggregated_data[p][1]

        # bifurcation bhk wise
        bhk_wise_aggregated_data = {}
        for i in rera_keywords['Final BHK'].dropna().unique():
            bhk_wise_aggregated_data[i] = [0, 0]
            
        for property_type, data in bhk_info.items():
            property_type_lower = str(property_type).upper().strip()
            if property_type_lower == 'NA' or property_type_lower == '' or property_type_lower == 'NULL':
                bhk_value = 'OTHERS'
                bhk_wise_aggregated_data[bhk_value][0] += data['total']
                bhk_wise_aggregated_data[bhk_value][1] += data['sold']
            else:
                try:
                    data = eval(str(data).lower())
                    bhk_value = rera_keywords[rera_keywords['Keywords'] == property_type_lower]['Final BHK'].values[0]
                    bhk_wise_aggregated_data[bhk_value][0] += data['total']
                    bhk_wise_aggregated_data[bhk_value][1] += data['sold']
                except (IndexError, KeyError, SyntaxError):
                    # Default to 'OTHERS' if keyword mapping fails
                    bhk_value = 'OTHERS'
                    if bhk_value not in bhk_wise_aggregated_data:
                        bhk_wise_aggregated_data[bhk_value] = [0, 0]
                    bhk_wise_aggregated_data[bhk_value][0] += data['total']
                    bhk_wise_aggregated_data[bhk_value][1] += data['sold']

        for p in bhk_wise_aggregated_data.keys():
            if bhk_wise_aggregated_data[p][0] == 0:
                continue
            explode_rera.loc[idx, p + ' Total'] = bhk_wise_aggregated_data[p][0]
            explode_rera.loc[idx, p + ' Sold - RERA'] = bhk_wise_aggregated_data[p][1]
            explode_rera.loc[idx, p + ' Unsold - RERA'] = bhk_wise_aggregated_data[p][0] - bhk_wise_aggregated_data[p][1]

        sold = 0
        total = 0
        for v in bhk_wise_aggregated_data.values():
            total += v[0]
            sold += v[1]
        explode_rera.loc[idx, 'total_units'] = total
        explode_rera.loc[idx, 'sold_units_rera'] = sold
        explode_rera.loc[idx, 'Unsold_units_rera'] = total - sold

    def process_date(x):
        try:
            x = eval(x)[0]
            x = x.replace("-", "/")
            return x
        except:
            return x.replace("-", "/")

    # separate quarter
    explode_rera['Commencement quarter'] = explode_rera['Commencement quarter and Total'].apply(lambda x: eval(x)[0][0])
    explode_rera['Completion date(As Per RERA) for Phases'] = explode_rera['Completion date(As Per RERA)'].apply(process_date)
    explode_rera['Commencement date (As Per RERA) for Phases'] = explode_rera['commencement_date'].apply(process_date)

    explode_rera.loc[explode_rera['Commencement date (As Per RERA) for Phases'] == 'Not available', 'Commencement date (As Per RERA) for Phases'] = explode_rera[explode_rera['Commencement date (As Per RERA) for Phases'] == 'Not available']['Completion date(As Per RERA) for Phases'].apply(lambda row: (datetime.strptime(row, '%d/%m/%Y') - relativedelta(years=4)).strftime("%d/%m/%Y"))

    # create 2 columns - Final Commencement date of the Project - oldest date for a project , Final Completion date of the Project - farthest date for the project
    for idx in explode_rera['Index'].unique()[:]:
        com_dates = explode_rera[(explode_rera['Index'] == idx)]['Commencement date (As Per RERA) for Phases'].to_list()
        com_dates = [datetime.strptime(v, "%d/%m/%Y") for v in com_dates]
        min_date = min(com_dates).strftime("%d/%m/%Y")
        explode_rera.loc[explode_rera['Index'] == idx, 'Final Commencement date of the Project'] = min_date

        com_dates = explode_rera[(explode_rera['Index'] == idx)]['Completion date(As Per RERA) for Phases'].to_list()
        com_dates = [datetime.strptime(v, "%d/%m/%Y") for v in com_dates]
        min_date = max(com_dates).strftime("%d/%m/%Y")
        explode_rera.loc[explode_rera['Index'] == idx, 'Final Completion date of the Project'] = min_date

    # Process carpet area ranges - FIXED SECTION
    for idx, value in explode_rera.iloc[:].iterrows():
        new_ca = {}
        old_list = eval(value['carpet_area_info'].lower())

        # merge all same type of bhk
        if '[[' in str(old_list):
            old_list = old_list[0]
            
        for item in old_list:
            for key, value_item in item.items():
                new_key = str(key).replace(" bhk", "bhk")
                new_key = new_key.upper()
                new_ca.setdefault(new_key, []).extend(value_item)
                if new_key not in new_ca:
                    new_ca[new_key] = []
                    new_ca[new_key].extend(value_item)
                else:
                    new_ca[new_key].extend(value_item)

        # merge same type bhk having different type of keyword
        bhk_wise_aggregated_data = {}
        for i in rera_keywords['Final BHK'].dropna().unique():
            bhk_wise_aggregated_data[i] = []
            
        for property_type, data in new_ca.items():
            property_type_lower = str(property_type).upper().strip()
            if property_type_lower == 'NA' or property_type_lower == "" or property_type_lower == 'NULL':
                bhk_value = 'OTHERS'
                bhk_wise_aggregated_data[bhk_value].extend(data)
            else:
                try:
                    data = eval(str(data).lower())
                    bhk_value = rera_keywords[rera_keywords['Keywords'] == property_type_lower]['Final BHK'].values[0]
                    bhk_wise_aggregated_data[bhk_value].extend(data)
                except (IndexError, KeyError, SyntaxError):
                    bhk_value = 'OTHERS'
                    bhk_wise_aggregated_data[bhk_value].extend(data)

        all_ca = []
        for p in bhk_wise_aggregated_data.keys():
            if bhk_wise_aggregated_data[p] == []:
                continue
            else:
                all_ca.extend(bhk_wise_aggregated_data[p])
                
                # FIX: Filter out empty strings and invalid values before conversion
                bha_ca = []
                for v in bhk_wise_aggregated_data[p]:
                    v_clean = re.sub(r'(\d+\.\d+)\.', r'\1', str(v))
                    v_clean = re.sub(r'(\d+)\.\.(\d+)', r'\1.\2', v_clean)
                    v_clean = v_clean.strip()
                    
                    # Only process if it's a valid number string
                    if v_clean and v_clean.replace('.', '').replace('-', '').isdigit():
                        try:
                            bha_ca.append(float(v_clean))
                        except ValueError:
                            continue
                
                if bha_ca:
                    explode_rera.loc[idx, p + " ca range (in sqmt.)"] = str(min(bha_ca)) + " - " + str(max(bha_ca))
        
        if all_ca != []:
            # FIX: Filter all_ca similarly
            filtered_all_ca = []
            for v in all_ca:
                v_clean = re.sub(r'(\d+\.\d+)\.', r'\1', str(v))
                v_clean = re.sub(r'(\d+)\.\.(\d+)', r'\1.\2', v_clean)
                v_clean = v_clean.strip()
                
                if v_clean and v_clean.replace('.', '').replace('-', '').isdigit():
                    try:
                        filtered_all_ca.append(float(v_clean))
                    except ValueError:
                        continue
            
            if filtered_all_ca:
                explode_rera.loc[idx, "Carpet area range (whole project)"] = str(min(filtered_all_ca)) + " - " + str(max(filtered_all_ca))

    # Process sanctioned floors
    for idx, value in explode_rera.iterrows():
        if value['Number of Sanctioned Floor'] == '' or value['Number of Sanctioned Floor'] == "{}" or pd.isna(value['Number of Sanctioned Floor']):
            explode_rera.loc[idx, 'min no sac floor'] = None
            explode_rera.loc[idx, 'max no sac floor'] = None
            continue
            
        sac_floor = eval(value['Number of Sanctioned Floor'])
        floors = []
        for v in sac_floor.values():
            floors.append(v)
            
        if len(floors) == 1:
            explode_rera.loc[idx, 'min no sac floor'] = floors[0]
            explode_rera.loc[idx, 'max no sac floor'] = floors[0]
            continue
            
        explode_rera.loc[idx, 'min no sac floor'] = min(floors)
        explode_rera.loc[idx, 'max no sac floor'] = max(floors)

    # Check totals
    explode_rera[explode_rera['plot_area'].notna()]
    check_df = explode_rera.groupby(['Index', 'rera_project', 'grand_total'])['total_units'].sum().reset_index()
    # check_df[check_df['grand_total'] != check_df['total_units']].to_excel(out("Not matched total_units.xlsx"), index=False)
    
    explode_rera['Residential Share (in %)'] = explode_rera['Flat Total'] * 100 / explode_rera['total_units']
    explode_rera['Commercial Share (in %)'] = (explode_rera['Shop Total'] + explode_rera['Office Total']) * 100 / explode_rera['total_units']
    explode_rera['Others Share (in %)'] = explode_rera['Others Total'] * 100 / explode_rera['total_units']
    explode_rera[['Residential Share (in %)', 'Commercial Share (in %)', 'Others Share (in %)']] = explode_rera[['Residential Share (in %)', 'Commercial Share (in %)', 'Others Share (in %)']].round(2)

    # Define all the columns you want in your final output
    desired_columns = [
        'Index', 'city', 'city_id', 'loc_id', 'proj_id', 'rera_project', 'rera_project_(With Phases)', 'rera_location',
        'organization_individual', 'project_lat', 'Project_lng', 'project_type',
        'Phase count', 'Total Building Count', 'tower_completion',
        'Commencement date (As Per RERA) for Phases', 'Final Commencement date of the Project',
        'Completion date(As Per RERA) for Phases', 'Final Completion date of the Project',
        'building_wise_total_sold_units', 'Number of Sanctioned Floor',
        'bhk_wise_total_sold', 'carpet_wise_total_sold_units', 'Commencement quarter',
        'total_units', 'sold_units_rera', 'Total Carpet area supplied (sqmtr)',
        'Total Carpet area consumed (sqmtr) - RERA', 'Residential Share (in %)',
        'Commercial Share (in %)', 'Others Share (in %)',
        'min no sac floor', 'max no sac floor', 'Total FSI (sqmtr)', 'Plot Area (sqmtr)',
        
        # Flat/Shop/Office/Others columns
        'Flat Total', 'Flat Sold - RERA', 'Flat Unsold - RERA',
        'Shop Total', 'Shop Sold - RERA', 'Shop Unsold - RERA',
        'Office Total', 'Office Sold - RERA', 'Office Unsold - RERA',
        'Others Total', 'Others Sold - RERA', 'Others Unsold - RERA',
        
        # BHK Total columns (in specific order)
        '<1BHK Total', '<1BHK Sold - RERA', '<1BHK Unsold - RERA',
        '1BHK Total', '1BHK Sold - RERA', '1BHK Unsold - RERA',
        '1.5BHK Total', '1.5BHK Sold - RERA', '1.5BHK Unsold - RERA',
        '2BHK Total', '2BHK Sold - RERA', '2BHK Unsold - RERA',
        '2.5BHK Total', '2.5BHK Sold - RERA', '2.5BHK Unsold - RERA',
        '2.75BHK Total', '2.75BHK Sold - RERA', '2.75BHK Unsold - RERA',
        '3BHK Total', '3BHK Sold - RERA', '3BHK Unsold - RERA',
        '>3BHK Total', '>3BHK Sold - RERA', '>3BHK Unsold - RERA',
        '2.25BHK Total', '2.25BHK Sold - RERA', '2.25BHK Unsold - RERA',
        
        # UNDEFINED FLATS
        'UNDEFINED FLATS Total', 'UNDEFINED FLATS Sold - RERA', 'UNDEFINED FLATS Unsold - RERA',
        
        # SHOP/OFFICE/OTHERS
        # 'SHOP Total', 'SHOP Sold - RERA', 'SHOP Unsold - RERA',
        # 'OFFICE Total', 'OFFICE Sold - RERA', 'OFFICE Unsold - RERA',
        # 'OTHERS Total', 'OTHERS Sold - RERA', 'OTHERS Unsold - RERA',
        
        # CA Range columns (in specific order)
        '<1BHK ca range (in sqmt.)',
        '1BHK ca range (in sqmt.)',
        '1.5BHK ca range (in sqmt.)',
        '2.25BHK ca range (in sqmt.)',
        '2BHK ca range (in sqmt.)',
        '2.5BHK ca range (in sqmt.)',
        '2.75BHK ca range (in sqmt.)',
        '3BHK ca range (in sqmt.)',
        '>3BHK ca range (in sqmt.)',
        'UNDEFINED FLATS ca range (in sqmt.)',
        'SHOP ca range (in sqmt.)',
        'OFFICE ca range (in sqmt.)',
        'OTHERS ca range (in sqmt.)',
        'Carpet area range (whole project)'
    ]

    # Function to ensure all columns exist with proper default values
    for col in desired_columns:
        if col not in explode_rera.columns:
            explode_rera[col] = 0

    simplified_rera = explode_rera[['Index', 'city', 'city_id', 'loc_id', 'proj_id', 'rera_project', 'rera_project_(With Phases)', 'rera_location',
                                    'organization_individual', 'project_lat', 'Project_lng', 'project_type', 'Phase count', 
                                    'Total Building Count', 'tower_completion',
                                    'Commencement date (As Per RERA) for Phases', 'Final Commencement date of the Project', 
                                    'Completion date(As Per RERA) for Phases', 'Final Completion date of the Project',
                                    'building_wise_total_sold_units', 'Number of Sanctioned Floor',
                                    'bhk_wise_total_sold', 'carpet_wise_total_sold_units', 'Commencement quarter', 
                                    'total_units', 'sold_units_rera', 'Total Carpet area supplied (sqmtr)',
                                    'Total Carpet area consumed (sqmtr) - RERA', 'Residential Share (in %)',
                                    'Commercial Share (in %)', 'Others Share (in %)',
                                    'min no sac floor', 'max no sac floor', 'Total FSI (sqmtr)', 'Plot Area (sqmtr)',
                                    'Flat Total', 'Flat Sold - RERA', 'Flat Unsold - RERA', 'Shop Total', 
                                    'Shop Sold - RERA', 'Shop Unsold - RERA', 'Office Total',
                                    'Office Sold - RERA', 'Office Unsold - RERA', 'Others Total', 
                                    'Others Sold - RERA', 'Others Unsold - RERA',
                                    '<1BHK Total', '<1BHK Sold - RERA', '<1BHK Unsold - RERA',
                                    '1BHK Total', '1BHK Sold - RERA', '1BHK Unsold - RERA', 
                                    '1.5BHK Total', '1.5BHK Sold - RERA', '1.5BHK Unsold - RERA',
                                    '2BHK Total', '2BHK Sold - RERA', '2BHK Unsold - RERA', 
                                    '2.5BHK Total', '2.5BHK Sold - RERA', '2.5BHK Unsold - RERA', 
                                    '2.75BHK Total', '2.75BHK Sold - RERA', '2.75BHK Unsold - RERA',
                                    '3BHK Total', '3BHK Sold - RERA', '3BHK Unsold - RERA', 
                                    '>3BHK Total', '>3BHK Sold - RERA', '>3BHK Unsold - RERA',
                                    '2.25BHK Total', '2.25BHK Sold - RERA', '2.25BHK Unsold - RERA',
                                    'UNDEFINED FLATS Total', 'UNDEFINED FLATS Sold - RERA', 'UNDEFINED FLATS Unsold - RERA',
                                    # 'SHOP Total', 'SHOP Sold - RERA', 'SHOP Unsold - RERA', 
                                    # 'OFFICE Total', 'OFFICE Sold - RERA', 'OFFICE Unsold - RERA',
                                    # 'OTHERS Total', 'OTHERS Sold - RERA', 'OTHERS Unsold - RERA',
                                    '<1BHK ca range (in sqmt.)',
                                    '1BHK ca range (in sqmt.)', '1.5BHK ca range (in sqmt.)', "2.25BHK ca range (in sqmt.)",
                                    '2BHK ca range (in sqmt.)', '2.5BHK ca range (in sqmt.)', "2.75BHK ca range (in sqmt.)",
                                    '3BHK ca range (in sqmt.)', '>3BHK ca range (in sqmt.)',
                                    'UNDEFINED FLATS ca range (in sqmt.)',
                                    'SHOP ca range (in sqmt.)',
                                    'OFFICE ca range (in sqmt.)',
                                    'OTHERS ca range (in sqmt.)',
                                    'Carpet area range (whole project)']]

    # simplified_rera.to_excel(out("project_cum_rera_entry.xlsx"), index=False)
    
    # List of columns to delete
    columns_to_delete = [
        "Total Carpet area supplied (sqmtr)",
        "Total Carpet area consumed (sqmtr) - RERA"
    ]
    df = simplified_rera.copy()
    df.drop(columns=columns_to_delete, inplace=True)

    df["Carpet_area_dic"] = df["carpet_wise_total_sold_units"]
    
    # Ensure all data is in a consistent format
    def normalize_carpet_wise_data(data):
        try:
            if isinstance(data, str):
                data = ast.literal_eval(data)

            if isinstance(data, list) and all(isinstance(item, dict) for sublist in data for item in sublist):
                normalized = {}
                for sublist in data:
                    for item in sublist:
                        for unit, details in item.items():
                            if unit not in normalized:
                                normalized[unit] = {}
                            if isinstance(details, dict):
                                for carpet_area, counts in details.items():
                                    normalized[unit][carpet_area] = counts
                            elif isinstance(details, list):
                                normalized.setdefault("UNDEFINED", {})[unit] = details
                return normalized
        except (ValueError, SyntaxError):
            return {}
        return {}

    df["Carpet_area_dic"] = df["Carpet_area_dic"].apply(normalize_carpet_wise_data)
    df['bhk_wise_total_sold'] = df['bhk_wise_total_sold'].apply(lambda x: ast.literal_eval(x) if isinstance(x, str) else x)

    def process_rows_with_full_columns(row):
        rows = []
        if row["Carpet_area_dic"]:
            for unit, details in row["Carpet_area_dic"].items():
                for carpet_area, counts in details.items():
                    rows.append({
                        **row,
                        "Unit_Specification": unit,
                        "Carpet_area": carpet_area,
                        "Total": counts[0],
                        "Sold": counts[1]
                    })
        elif row["bhk_wise_total_sold"]:
            for unit, details in row["bhk_wise_total_sold"].items():
                rows.append({
                    **row,
                    "Unit_Specification": unit,
                    "Carpet_area": details.get("avg_area", None),
                    "Total": details.get("total", 0),
                    "Sold": details.get("sold", 0)
                })
        else:
            rows.append({
                **row,
                "Unit_Specification": "NA",
                "Carpet_area": 0,
                "Total": 0,
                "Sold": 0
            })
        return rows

    processed_data_full = []
    for _, row in df.iterrows():
        processed_data_full.extend(process_rows_with_full_columns(row))

    expanded_df = pd.DataFrame(processed_data_full)

    expanded_df['Carpet_area'] = expanded_df['Carpet_area'].astype(str)
    for i in range(len(expanded_df)):
        expanded_df.at[i, 'Carpet_area'] = expanded_df.at[i, 'Carpet_area'].replace('..', '.')
        if expanded_df.at[i, 'Carpet_area'][-1] == ".":
            expanded_df.at[i, 'Carpet_area'] = expanded_df.at[i, 'Carpet_area'][:-1]

    expanded_df['Carpet_area'] = expanded_df['Carpet_area'].astype(float)
    expanded_df['Carpet_area_supplied'] = expanded_df['Carpet_area'] * expanded_df['Total']
    expanded_df['Carpet_area_consumed'] = expanded_df['Carpet_area'] * expanded_df['Sold']
    
    rera_keywords["Final Property Type"] = rera_keywords["Final Property Type"].apply(lambda x: x.title() if isinstance(x, str) else x)

    expanded_df["Unit_Specification"].replace(" ", "", regex=True, inplace=True)
    expanded_df["Unit_Specification"] = expanded_df["Unit_Specification"].str.upper()

    rera_keywords["Keywords"].replace(" ", "", regex=True, inplace=True)
    rera_keywords["Keywords"] = rera_keywords["Keywords"].str.upper()

    proptype_mapping = dict(zip(rera_keywords["Keywords"], rera_keywords["Final Property Type"]))
    bhk_mapping = dict(zip(rera_keywords["Keywords"], rera_keywords["Final BHK"]))

    expanded_df["Proptype"] = expanded_df["Unit_Specification"].map(proptype_mapping)
    expanded_df["FinalBHK"] = expanded_df["Unit_Specification"].map(bhk_mapping)

    expanded_df["Proptype"] = expanded_df["Proptype"].fillna("Others")
    expanded_df["FinalBHK"] = expanded_df["FinalBHK"].fillna("UNDEFINED OTHERS")
    expanded_df["FinalBHK"] = expanded_df["FinalBHK"].str.upper()

    df = expanded_df

    final_bhk_columns = [
        f"{bhk}_Carpet_area_consumed" for bhk in [
            "1.5BHK", "1BHK", "<1BHK", "2.5BHK", "2BHK", ">3BHK", "3BHK", "2.25BHK", "2.75BHK",
            "UNDEFINED FLATS"#, "OTHERS", "OFFICE", "SHOP"
        ]
    ] + [
        f"{bhk}_Carpet_area_supplied" for bhk in [
            "1.5BHK", "1BHK", "<1BHK", "2.5BHK", "2BHK", ">3BHK", "3BHK", "2.25BHK", "2.75BHK",
            "UNDEFINED FLATS"#, "OTHERS", "OFFICE", "SHOP"
        ]
    ]

    proptype_columns = [
        f"{proptype}_proptype_Carpet_area_consumed" for proptype in ["Office", "Others", "Shop", "Flat"]
    ] + [
        f"{proptype}_proptype_Carpet_area_supplied" for proptype in ["Office", "Others", "Shop", "Flat"]
    ]

    df = df.assign(**{col: 0 for col in final_bhk_columns + proptype_columns})

    float_columns = [c for c in df.columns if "_Carpet_area_supplied" in c or "_Carpet_area_consumed" in c]

    for col in float_columns:
        df[col] = df[col].astype("float64")

    df.reset_index(drop=True, inplace=True)

    for index, row in df.iterrows():
        final_bhk_key = row["FinalBHK"]
        proptype_key = row["Proptype"]

        if f"{final_bhk_key}_Carpet_area_consumed" in df.columns:
            df.at[index, f"{final_bhk_key}_Carpet_area_consumed"] = row["Carpet_area_consumed"]
        if f"{final_bhk_key}_Carpet_area_supplied" in df.columns:
            df.at[index, f"{final_bhk_key}_Carpet_area_supplied"] = float(row["Carpet_area_supplied"])

        if f"{proptype_key}_proptype_Carpet_area_consumed" in df.columns:
            df.at[index, f"{proptype_key}_proptype_Carpet_area_consumed"] = row["Carpet_area_consumed"]
        if f"{proptype_key}_proptype_Carpet_area_supplied" in df.columns:
            df.at[index, f"{proptype_key}_proptype_Carpet_area_supplied"] = row["Carpet_area_supplied"]

    df.rename(columns={'rera_project_(With Phases)': 'rera_project (With RERA Entry)'}, inplace=True)

    group_by_columns = ['Index', 'rera_project', 'rera_project (With RERA Entry)', 'rera_location', 'organization_individual']
    numeric_columns = [col for col in df.columns if '_Carpet_area_consumed' in col or '_Carpet_area_supplied' in col]

    aggregated_df = (
        df.groupby(group_by_columns, as_index=False)
        .agg({**{col: 'sum' for col in numeric_columns}, **{col: 'first' for col in df.columns if col not in numeric_columns}})
    )

    aggregated_df = aggregated_df[df.columns]
    aggregated_df.rename(columns=lambda x: x.replace("proptype_", ""), inplace=True)

    columns_to_sum_proptype_supplied = [
        "Office_Carpet_area_supplied",
        "Others_Carpet_area_supplied",
        "Shop_Carpet_area_supplied",
        "Flat_Carpet_area_supplied"
    ]
    aggregated_df["Total Carpet area supplied (sqmtr)"] = aggregated_df[columns_to_sum_proptype_supplied].sum(axis=1)

    columns_to_sum_proptype_consumed = [
        "Office_Carpet_area_consumed",
        "Others_Carpet_area_consumed",
        "Shop_Carpet_area_consumed",
        "Flat_Carpet_area_consumed"
    ]
    aggregated_df["Total Carpet area consumed (sqmtr) - RERA"] = aggregated_df[columns_to_sum_proptype_consumed].sum(axis=1)

    aggregated_df["Residential sqmtr Share (in %)"] = (aggregated_df["Flat_Carpet_area_supplied"] / aggregated_df["Total Carpet area supplied (sqmtr)"]) * 100
    aggregated_df["Commercial sqmtr Share (in %)"] = ((aggregated_df["Office_Carpet_area_supplied"] + aggregated_df["Shop_Carpet_area_supplied"]) / aggregated_df["Total Carpet area supplied (sqmtr)"]) * 100
    aggregated_df["Other sqmtr Share (in %)"] = (aggregated_df["Others_Carpet_area_supplied"] / aggregated_df["Total Carpet area supplied (sqmtr)"]) * 100

    aggregated_df[["Residential sqmtr Share (in %)", "Commercial sqmtr Share (in %)", "Other sqmtr Share (in %)"]] = aggregated_df[["Residential sqmtr Share (in %)", "Commercial sqmtr Share (in %)", "Other sqmtr Share (in %)"]].fillna(0).round(2)

    columns_to_delete = [
        "Unit_Specification",
        "Carpet_area",
        "Total",
        "Sold",
        "Carpet_area_supplied",
        "Carpet_area_consumed",
        "Proptype",
        "FinalBHK",
        "Carpet_area_dic"
    ]

    aggregated_df.drop(columns=columns_to_delete, inplace=True)

    columns_to_rename = [
        "1.5BHK_Carpet_area_consumed", "1BHK_Carpet_area_consumed", "<1BHK_Carpet_area_consumed",
        "2.5BHK_Carpet_area_consumed", "2.75BHK_Carpet_area_consumed", "2.25BHK_Carpet_area_consumed",
        "2BHK_Carpet_area_consumed", ">3BHK_Carpet_area_consumed", "3BHK_Carpet_area_consumed", 
        "UNDEFINED FLATS_Carpet_area_consumed",
        # "OTHERS_Carpet_area_consumed", "OFFICE_Carpet_area_consumed", "SHOP_Carpet_area_consumed",
        "1.5BHK_Carpet_area_supplied", "1BHK_Carpet_area_supplied", "<1BHK_Carpet_area_supplied",
        "2.5BHK_Carpet_area_supplied", "2.75BHK_Carpet_area_supplied", "2.25BHK_Carpet_area_supplied",
        "2BHK_Carpet_area_supplied", ">3BHK_Carpet_area_supplied", "3BHK_Carpet_area_supplied",
        # "OTHERS_Carpet_area_supplied", "OFFICE_Carpet_area_supplied", "SHOP_Carpet_area_supplied", 
        "UNDEFINED FLATS_Carpet_area_supplied",
        "Office_Carpet_area_consumed", "Others_Carpet_area_consumed", "Shop_Carpet_area_consumed",
        "Flat_Carpet_area_consumed", "Office_Carpet_area_supplied", "Others_Carpet_area_supplied",
        "Shop_Carpet_area_supplied", "Flat_Carpet_area_supplied"
    ]

    aggregated_df.rename(columns={col: f"{col}_RERA" for col in columns_to_rename}, inplace=True)

    aggregated_df.rename(columns={
        'Commencement date (As Per RERA) for Phases': 'Commencement date (As Per RERA) for RERA Entry',
        'Completion date(As Per RERA) for Phases': 'Completion date(As Per RERA) for RERA Entry',
        'Phase count': 'RERA Entry count',
        'Total Building Count': 'Total Block Count'
    }, inplace=True)

    return aggregated_df

final_df = rera(rera_grand, rera_keywords)
final_df.to_excel(out("Total - Project cum RERA Entry.xlsx"), sheet_name="Total - Project cum RERA Entry", index=False)
print('Finished processing adb2_phase_wise_info.py')

# =========================================
# --- FROM location_wise_rera_code.py ---
# =========================================

# from turtle import pd
import pandas as pd
import openpyxl


df=pd.read_excel(out("Total - Project cum RERA Entry.xlsx"))

def location(df):
    print("Script Started")
    import pandas as pd
# Assuming df is already loaded with the data
# df['Commencement date(As Per RERA)'] = pd.to_datetime(df['Commencement date (As Per RERA) for RERA Entry'], errors='coerce')
    df['Commencement date (As Per RERA) for RERA Entry'] = pd.to_datetime(
        df['Commencement date (As Per RERA) for RERA Entry'], 
        format='%d/%m/%Y',  # Ensure correct format
        errors='coerce'
    )
    # oldest Commencement Date for each project
    df_oldest_commencement = df.groupby(['Index','city','city_id','loc_id','proj_id','rera_location', 'rera_project'])['Commencement date (As Per RERA) for RERA Entry'].min().reset_index()
    df = pd.merge(df, df_oldest_commencement, on=['Index','city','city_id','loc_id','proj_id','rera_location', 'rera_project'], suffixes=('', '_oldest'))
    df['Commencement Year'] = df['Commencement date (As Per RERA) for RERA Entry_oldest'].dt.year
    df['Commencement Quarter'] = df['Commencement date (As Per RERA) for RERA Entry_oldest'].dt.quarter

    

    # completion year
    df['Completion date(As Per RERA) for RERA Entry'] = pd.to_datetime(df['Completion date(As Per RERA) for RERA Entry'], format='%d/%m/%Y', errors='coerce')
    # oldest Commencement Date for each project
    df_newest_Completion = df.groupby(['Index','city','city_id','loc_id','proj_id','rera_location', 'rera_project'])['Completion date(As Per RERA) for RERA Entry'].max().reset_index()
    df = pd.merge(df, df_newest_Completion, on=['Index','city','city_id','loc_id','proj_id','rera_location', 'rera_project'], suffixes=('', '_newest'))
    df['Completion Year'] = df['Completion date(As Per RERA) for RERA Entry_newest'].dt.year
    df['Completion Quarter'] = df['Completion date(As Per RERA) for RERA Entry_newest'].dt.quarter



    #commencement_counts = df.groupby(['rera_location', 'Commencement Year'])['rera_project'].nunique().reset_index(name='Commencement Count by project')
    commencement_counts = df.groupby(['city','city_id','rera_location', 'Commencement Year'])['Index'].nunique().reset_index(name='Total project Commenced')
    completion_counts = df.groupby(['city','city_id','rera_location', 'Completion Year'])['Index'].nunique().reset_index(name='Completion Count by project')
    # Rename columns
    commencement_counts = commencement_counts.rename(columns={'Commencement Year': 'Year', 'Commencement Quarter': 'Quarter'})
    completion_counts = completion_counts.rename(columns={'Completion Year': 'Year', 'Completion Quarter': 'Quarter'})


    combined_counts = pd.merge(commencement_counts, completion_counts, on=['city','city_id','rera_location', 'Year'], how='outer')
    combined_counts[['Total project Commenced', 'Completion Count by project']] = combined_counts[['Total project Commenced', 'Completion Count by project']].fillna(0).astype(int)
    print(combined_counts)

    floor_counts = df[df['max no sac floor'] > 0].groupby(['city','city_id','rera_location', 'Commencement Year'])['max no sac floor'].apply(lambda x: x[x > 0].mean()).reset_index()#.mean().reset_index()

# Rename columns for clarity
    floor_counts = floor_counts.rename(columns={
        'Commencement Year': 'Year', 
        'max no sac floor': 'Average Floor Count'
    })

    # Merge the average floor count with the combined DataFrame
    combined_counts = pd.merge(combined_counts, floor_counts, on=['city','city_id','rera_location', 'Year'], how='outer')

    # Fill NaN values with 0 and convert to integer
    combined_counts['Average Floor Count'] = combined_counts['Average Floor Count'].fillna(0).astype(int)

    df['Commencement date (As Per RERA) for RERA Entry'] = pd.to_datetime(
    df['Commencement date (As Per RERA) for RERA Entry'], 
    format='%d/%m/%Y',  # Ensure correct format
    errors='coerce'
    )
    df['Completion date(As Per RERA) for RERA Entry'] = pd.to_datetime(
        df['Completion date(As Per RERA) for RERA Entry'], 
        format='%d/%m/%Y',  # Ensure correct format
        errors='coerce'
    )

    df['Commencement Year'] = df['Commencement date (As Per RERA) for RERA Entry'].dt.year
    df['Commencement Quarter'] = df['Commencement date (As Per RERA) for RERA Entry'].dt.quarter
    df['Completion Year'] = df['Completion date(As Per RERA) for RERA Entry'].dt.year
    df['Completion Quarter'] = df['Completion date(As Per RERA) for RERA Entry'].dt.quarter



    for bhk_type in [    'Flat Total', 'Flat Sold - RERA', 'Shop Total', 'Shop Sold - RERA', 'Office Total', 'Office Sold - RERA',
        'Others Total', 'Others Sold - RERA', #'OTHERS Total', 'OTHERS Sold - RERA',
        '1BHK Total', '1BHK Sold - RERA', '2BHK Total', '2BHK Sold - RERA', '3BHK Total', '3BHK Sold - RERA',
        #'4BHK Total', '4BHK Sold - RERA',
                    #'SHOP Total', 'SHOP Sold - RERA', 'OFFICE Total', 'OFFICE Sold - RERA',
        '<1BHK Total', '<1BHK Sold - RERA', '1.5BHK Total', '1.5BHK Sold - RERA', '2.5BHK Total', '2.5BHK Sold - RERA',
         '2.25BHK Total','2.25BHK Sold - RERA','2.75BHK Total', '2.75BHK Sold - RERA',
                    '>3BHK Total',
        '>3BHK Sold - RERA',
        'UNDEFINED FLATS Total', 'UNDEFINED FLATS Sold - RERA', 'Total FSI (sqmtr)', 'Plot Area (sqmtr)',
        'Total Carpet area supplied (sqmtr)', 'Total Carpet area consumed (sqmtr) - RERA',
        '1.5BHK_Carpet_area_consumed_RERA', '1BHK_Carpet_area_consumed_RERA', '<1BHK_Carpet_area_consumed_RERA','2.25BHK_Carpet_area_consumed_RERA', 
                    '2.5BHK_Carpet_area_consumed_RERA', '2.75BHK_Carpet_area_consumed_RERA', 
                    '2BHK_Carpet_area_consumed_RERA', 
                    '>3BHK_Carpet_area_consumed_RERA', '3BHK_Carpet_area_consumed_RERA',
                    'UNDEFINED FLATS_Carpet_area_consumed_RERA', #'OTHERS_Carpet_area_consumed_RERA',
                    #'OFFICE_Carpet_area_consumed_RERA', 'SHOP_Carpet_area_consumed_RERA',
                    '1.5BHK_Carpet_area_supplied_RERA', 
                    '1BHK_Carpet_area_supplied_RERA', '<1BHK_Carpet_area_supplied_RERA', '2.25BHK_Carpet_area_supplied_RERA', 
                    '2.5BHK_Carpet_area_supplied_RERA', '2.75BHK_Carpet_area_supplied_RERA', 
                    '2BHK_Carpet_area_supplied_RERA',
                    '>3BHK_Carpet_area_supplied_RERA', '3BHK_Carpet_area_supplied_RERA', 
                    'UNDEFINED FLATS_Carpet_area_supplied_RERA', #'OTHERS_Carpet_area_supplied_RERA',
                    #'OFFICE_Carpet_area_supplied_RERA', 'SHOP_Carpet_area_supplied_RERA',
                    'Office_Carpet_area_consumed_RERA', 
                    'Others_Carpet_area_consumed_RERA', 'Shop_Carpet_area_consumed_RERA', 'Flat_Carpet_area_consumed_RERA', 
                    'Office_Carpet_area_supplied_RERA', 'Others_Carpet_area_supplied_RERA', 'Shop_Carpet_area_supplied_RERA', 
                    'Flat_Carpet_area_supplied_RERA']:
        # Sum values of the current BHK type
        bhk_counts = df.groupby(['city','rera_location', 'Commencement Year'])[bhk_type].sum().reset_index()
        
        # Rename columns for clarity
        bhk_counts = bhk_counts.rename(columns={'Commencement Year': 'Year', bhk_type: f'{bhk_type}'})
        
        # Merge the BHK counts with the combined DataFrame
        combined_counts = pd.merge(combined_counts, bhk_counts, on=['city','rera_location', 'Year'], how='outer')

    combined_counts



    #unsold unit for bhk and property type wise
    commencement_counts = commencement_counts.rename(columns={
    'Commencement Year': 'Year', 
    'Commencement Quarter': 'Quarter'
    })

    unsold_mappings = {
        'Flat Total': 'Flat Sold - RERA', 'Shop Total': 'Shop Sold - RERA', 'Office Total': 'Office Sold - RERA', 'Others Total': 'Others Sold - RERA',
        '1BHK Total': '1BHK Sold - RERA', '2BHK Total': '2BHK Sold - RERA', '3BHK Total': '3BHK Sold - RERA', #'4BHK Total': '4BHK Sold - RERA',
        #'SHOP Total': 'SHOP Sold - RERA', 'OFFICE Total': 'OFFICE Sold - RERA', 
        '<1BHK Total': '<1BHK Sold - RERA', '1.5BHK Total': '1.5BHK Sold - RERA',
        '2.5BHK Total': '2.5BHK Sold - RERA','2.25BHK Total':'2.25BHK Sold - RERA','2.75BHK Total':'2.75BHK Sold - RERA', 
        '>3BHK Total': '>3BHK Sold - RERA',
        'UNDEFINED FLATS Total': 'UNDEFINED FLATS Sold - RERA',   # 'OTHERS Total':'OTHERS Sold - RERA'
    }
    unsold_counts = pd.DataFrame()

    for total_type, sold_type in unsold_mappings.items():
        
        total_counts = df.groupby(['city','city_id','rera_location', 'Commencement Year'])[total_type].sum().reset_index()
        sold_counts = df.groupby(['city','city_id','rera_location', 'Commencement Year'])[sold_type].sum().reset_index()
        
        # Rename columns for merging
        total_counts = total_counts.rename(columns={'Commencement Year': 'Year', total_type: 'Total'})
        sold_counts = sold_counts.rename(columns={'Commencement Year': 'Year', sold_type: 'Sold'})
            
        unsold = pd.merge(total_counts, sold_counts, on=['city','city_id','rera_location', 'Year'], how='outer')
        unsold['Unsold'] = unsold['Total'] - unsold['Sold']    
        # Select relevant columns and rename for clarity
        unsold = unsold[['city','city_id','rera_location', 'Year', 'Unsold']]
        unsold = unsold.rename(columns={'Unsold': f'{total_type} Unsold'})
        
        # Merge unsold data with the main unsold_counts DataFrame
        if unsold_counts.empty:
            unsold_counts = unsold
        else:
            unsold_counts = pd.merge(unsold_counts, unsold, on=['city','city_id','rera_location', 'Year'], how='outer')
    combined_counts = pd.merge(combined_counts, unsold_counts, on=['city','city_id','rera_location', 'Year'], how='outer')




    #Phase wise commencement and comletion date

    phase_counts = df.groupby(['city','city_id','rera_location','Commencement Year'])['rera_project (With RERA Entry)'].size().reset_index(name='Phases wise Commencement Count')
    phase_counts=phase_counts.rename(columns={'Commencement Year': 'Year'})
    combined_counts = pd.merge(combined_counts, phase_counts, on=['city','city_id','rera_location', 'Year'], how='outer')

    # completion date phase wise
    #df['Completion Year'] = pd.to_datetime(df['Completion date(As Per RERA) for RERA Entry'], errors='coerce').dt.year
    compl_phase_counts = df.groupby(['city', 'city_id', 'rera_location', 'Completion Year'])['rera_project (With RERA Entry)'].size().reset_index(name='Phases wise Completion Count')

    compl_phase_counts=compl_phase_counts.rename(columns={'Completion Year': 'Year'})
    combined_counts = pd.merge(combined_counts, compl_phase_counts, on=['city','city_id','rera_location', 'Year'], how='outer')



#Total No. of Buildings (based of projects)
    

    # df = pd.read_excel(r"D:\vs_project_search_engine\rera_making_db2_adb2\Mumbai_rera_simplified_sample(original).xlsx")
    df['Commencement date (As Per RERA) for RERA Entry'] = pd.to_datetime(
        df['Commencement date (As Per RERA) for RERA Entry'], 
        format='%d/%m/%Y',  # Ensure correct format
        errors='coerce'
    )
    df['Completion date(As Per RERA) for RERA Entry'] = pd.to_datetime(
        df['Completion date(As Per RERA) for RERA Entry'], 
        format='%d/%m/%Y',  # Ensure correct format
        errors='coerce'
    )

    df['Commencement Year'] = df['Commencement date (As Per RERA) for RERA Entry'].dt.year
    df['Commencement Quarter'] = df['Commencement date (As Per RERA) for RERA Entry'].dt.quarter
    df['Completion Year'] = df['Completion date(As Per RERA) for RERA Entry'].dt.year
    df['Completion Quarter'] = df['Completion date(As Per RERA) for RERA Entry'].dt.quarter



    # df.fillna(method='ffill', axis=0, inplace=True)  # Fill missing values by forward filling
    df.ffill(inplace=True)
    # Display the DataFrame
    df.head(10)
    df=df[df['Commencement quarter']!='Not Available']
    def find_year(x):
        try:
        
            return int(x.split("-")[1])
        except:
            return None
    df['Commencement Year(project wise)']=df['Commencement quarter'].apply(find_year)
    # oldest_year_df = df.groupby(['Index', 'rera_project (With RERA Entry)'])['Commencement Year'].min().reset_index(name='Commencement Year(project wise)')
    # df=df.merge(oldest_year_df, on=['Index', 'rera_project'], how='left')
    df['Building Count']=df['tower_completion'].apply(lambda x:len(eval(x).keys()))
    df1= df.groupby(['city','city_id','rera_location','Commencement Year(project wise)'])['Total Block Count'].sum().reset_index(name="Total No. of Blocks (based of projects)")
    df1=df1.rename(columns={'Commencement Year(project wise)': 'Year'})#.astype(int)
    combined_counts = pd.merge(combined_counts, df1, on=['city','city_id','rera_location', 'Year'], how='outer')
    combined_counts['Total No. of Blocks (based of projects)']=combined_counts['Total No. of Blocks (based of projects)'].fillna(0).astype(int)


#property type wise project wise count
    # file_path =r"D:\vs_project_search_engine\rera_making_db2_adb2\Mumbai_rera_simplified_sample(original).xlsx"
#df = pd.read_excel(file_path, sheet_name='Total - Project cum RERA Entry')
# Extract Quarter and Year from the corrected column name
#df['Commencement Quarter'] = pd.to_datetime(df['Commencement date (As Per RERA) for RERA Entry'], errors='coerce').dt.quarter
    df['Year'] = pd.to_datetime(df['Commencement date (As Per RERA) for RERA Entry'], errors='coerce').dt.year

    # Grouping and counting project_types
    property_type_counts = (
        df.groupby(['city','city_id','rera_location', 'Year', 'project_type'])
        .size()
        .unstack(fill_value=0)
        .reset_index()
    )

    # Rename columns to more descriptive names
    property_type_counts = property_type_counts.rename(columns={
        'Residential': 'No. of Residential Projects',
        'Commercial': 'No. of Commercial Projects',
        'Resi+Comm': 'No. of Resi+Comm Projects',
        'Other': 'No. of others projects',
        'Industrial': 'No. of Indusrial projects'
        # 'Mixed (Plots & Buildings)':'No. of others projects'
    })#.astype(int)

    # Merge the calculated property type counts with the combined_counts DataFrame
    combined_counts = pd.merge(combined_counts, property_type_counts, on=['city','city_id','rera_location', 'Year'], how='outer').fillna(0)#.astype(int)
    # Identify numeric columns to convert to integers
    # numeric_columns = property_type_counts.columns.difference(['rera_location', 'Year'])
    # numeric_columns = [col for col in numeric_columns if col in combined_counts.columns]

    # Apply .astype(int) only to numeric columns
    numeric_columns = combined_counts.select_dtypes(include='number').columns
    combined_counts[numeric_columns] = combined_counts[numeric_columns].fillna(0).astype(int)





#Total, sold for flat , shop, office and other
    combined_counts['Total Units']=combined_counts['Flat Total']+combined_counts['Shop Total']+combined_counts['Office Total']+combined_counts['Others Total']
    combined_counts['Total Sold']=combined_counts['Flat Sold - RERA']+combined_counts['Shop Sold - RERA']+combined_counts['Office Sold - RERA']+combined_counts['Others Sold - RERA']
    combined_counts['Total Unsold']=combined_counts['Total Units']-combined_counts['Total Sold']



    required_columns = ['city','city_id','rera_location', 'Year', 'Total project Commenced',
       'Completion Count by project', 'Average Floor Count',  'Phases wise Commencement Count',
       'Phases wise Completion Count',
       'Total No. of Blocks (based of projects)',
       'No. of Commercial Projects', 'No. of others projects',
       'No. of Residential Projects', 'Residential + Commercial',#'No. of Indusrial projects',
                                 'Total Units','Total Sold', 'Total Unsold','Total Carpet area supplied (sqmtr)', 'Total Carpet area consumed (sqmtr) - RERA','Total FSI (sqmtr)', 'Plot Area (sqmtr)',
       'Flat Total', 'Flat Sold - RERA','Flat Total Unsold', 'Shop Total','Shop Total Unsold',
       'Shop Sold - RERA', 'Office Total', 'Office Sold - RERA','Office Total Unsold',
       'Others Total', 'Others Sold - RERA','Others Total Unsold','1BHK Total', '1BHK Sold - RERA','1BHK Total Unsold','1.5BHK Total',
       '1.5BHK Sold - RERA','1.5BHK Total Unsold', '2BHK Total',
       '2BHK Sold - RERA','2BHK Total Unsold',
                                  '2.25BHK Total', '2.25BHK Sold - RERA','2.25BHK Total Unsold',
                                 '2.5BHK Total', '2.5BHK Sold - RERA','2.5BHK Total Unsold',
                                 '2.75BHK Total','2.75BHK Sold - RERA','2.75BHK Total Unsold',
                                 '3BHK Total', '3BHK Sold - RERA','3BHK Total Unsold',
       '>3BHK Total', '>3BHK Sold - RERA','>3BHK Total Unsold',
                                 '<1BHK Total', '<1BHK Sold - RERA','<1BHK Total Unsold', 
       'UNDEFINED FLATS Total', 'UNDEFINED FLATS Sold - RERA','UNDEFINED FLATS Total Unsold',#'SHOP Total',
       #'SHOP Sold - RERA','SHOP Total Unsold','OFFICE Total', 'OFFICE Sold - RERA','OFFICE Total Unsold','OTHERS Total', 'OTHERS Sold - RERA', 'OTHERS Total Unsold',
        '1.5BHK_Carpet_area_consumed_RERA', '1BHK_Carpet_area_consumed_RERA', '<1BHK_Carpet_area_consumed_RERA', 
                                 '2.25BHK_Carpet_area_consumed_RERA', 
                                 '2.5BHK_Carpet_area_consumed_RERA', '2.75BHK_Carpet_area_consumed_RERA', 
                                 '2BHK_Carpet_area_consumed_RERA', 
                 '>3BHK_Carpet_area_consumed_RERA', '3BHK_Carpet_area_consumed_RERA',
                                 'UNDEFINED FLATS_Carpet_area_consumed_RERA', #'OTHERS_Carpet_area_consumed_RERA','OFFICE_Carpet_area_consumed_RERA', 'SHOP_Carpet_area_consumed_RERA',
                  '1.5BHK_Carpet_area_supplied_RERA', 
                 '1BHK_Carpet_area_supplied_RERA', '<1BHK_Carpet_area_supplied_RERA', '2.25BHK_Carpet_area_supplied_RERA', '2.75BHK_Carpet_area_supplied_RERA',
                 '2.5BHK_Carpet_area_supplied_RERA',  '2BHK_Carpet_area_supplied_RERA',
                 '>3BHK_Carpet_area_supplied_RERA', '3BHK_Carpet_area_supplied_RERA', #
                                 'UNDEFINED FLATS_Carpet_area_supplied_RERA', #'OTHERS_Carpet_area_supplied_RERA',  'OFFICE_Carpet_area_supplied_RERA','SHOP_Carpet_area_supplied_RERA', 
                                  'Office_Carpet_area_consumed_RERA', 
                 'Others_Carpet_area_consumed_RERA', 'Shop_Carpet_area_consumed_RERA', 'Flat_Carpet_area_consumed_RERA', 
                 'Office_Carpet_area_supplied_RERA', 'Others_Carpet_area_supplied_RERA', 'Shop_Carpet_area_supplied_RERA', 
                 'Flat_Carpet_area_supplied_RERA'         ]
        # Add missing columns
    for col in required_columns:
        if col not in combined_counts.columns:
            combined_counts[col] = 0

    # Select in proper order
    combined_counts = combined_counts[required_columns]




    combined_counts=combined_counts[['rera_location','city', 'city_id', 'Year', 'Total project Commenced',
       'Completion Count by project', 'Average Floor Count',  'Phases wise Commencement Count',
       'Phases wise Completion Count',
       'Total No. of Blocks (based of projects)',
       'No. of Commercial Projects', 'No. of others projects',
       'No. of Residential Projects', 'Residential + Commercial',#'No. of Indusrial projects',
                                 'Total Units','Total Sold', 'Total Unsold','Total Carpet area supplied (sqmtr)', 'Total Carpet area consumed (sqmtr) - RERA','Total FSI (sqmtr)', 'Plot Area (sqmtr)',
       'Flat Total', 'Flat Sold - RERA','Flat Total Unsold', 'Shop Total','Shop Total Unsold',
       'Shop Sold - RERA', 'Office Total', 'Office Sold - RERA','Office Total Unsold',
       'Others Total', 'Others Sold - RERA','Others Total Unsold','1BHK Total', '1BHK Sold - RERA','1BHK Total Unsold','1.5BHK Total',
       '1.5BHK Sold - RERA','1.5BHK Total Unsold', '2BHK Total',
       '2BHK Sold - RERA','2BHK Total Unsold',
                                  '2.25BHK Total', '2.25BHK Sold - RERA','2.25BHK Total Unsold',
                                 '2.5BHK Total', '2.5BHK Sold - RERA','2.5BHK Total Unsold',
                                 '2.75BHK Total','2.75BHK Sold - RERA','2.75BHK Total Unsold',
                                 '3BHK Total', '3BHK Sold - RERA','3BHK Total Unsold',
       '>3BHK Total', '>3BHK Sold - RERA','>3BHK Total Unsold',
                                 '<1BHK Total', '<1BHK Sold - RERA','<1BHK Total Unsold', 
       'UNDEFINED FLATS Total', 'UNDEFINED FLATS Sold - RERA','UNDEFINED FLATS Total Unsold',#'SHOP Total',
       #'SHOP Sold - RERA','SHOP Total Unsold','OFFICE Total', 'OFFICE Sold - RERA','OFFICE Total Unsold','OTHERS Total', 'OTHERS Sold - RERA', 'OTHERS Total Unsold',
        '1.5BHK_Carpet_area_consumed_RERA', '1BHK_Carpet_area_consumed_RERA', '<1BHK_Carpet_area_consumed_RERA', 
                                 '2.25BHK_Carpet_area_consumed_RERA', 
                                 '2.5BHK_Carpet_area_consumed_RERA', '2.75BHK_Carpet_area_consumed_RERA', 
                                 '2BHK_Carpet_area_consumed_RERA', 
                 '>3BHK_Carpet_area_consumed_RERA', '3BHK_Carpet_area_consumed_RERA',
                                 'UNDEFINED FLATS_Carpet_area_consumed_RERA', #'OTHERS_Carpet_area_consumed_RERA','OFFICE_Carpet_area_consumed_RERA', 'SHOP_Carpet_area_consumed_RERA',
                  '1.5BHK_Carpet_area_supplied_RERA', 
                 '1BHK_Carpet_area_supplied_RERA', '<1BHK_Carpet_area_supplied_RERA', '2.25BHK_Carpet_area_supplied_RERA', '2.75BHK_Carpet_area_supplied_RERA',
                 '2.5BHK_Carpet_area_supplied_RERA',  '2BHK_Carpet_area_supplied_RERA',
                 '>3BHK_Carpet_area_supplied_RERA', '3BHK_Carpet_area_supplied_RERA', #
                                 'UNDEFINED FLATS_Carpet_area_supplied_RERA', #'OTHERS_Carpet_area_supplied_RERA',  'OFFICE_Carpet_area_supplied_RERA','SHOP_Carpet_area_supplied_RERA', 
                                  'Office_Carpet_area_consumed_RERA', 
                 'Others_Carpet_area_consumed_RERA', 'Shop_Carpet_area_consumed_RERA', 'Flat_Carpet_area_consumed_RERA', 
                 'Office_Carpet_area_supplied_RERA', 'Others_Carpet_area_supplied_RERA', 'Shop_Carpet_area_supplied_RERA', 
                 'Flat_Carpet_area_supplied_RERA'         ]]
    
    combined_counts=combined_counts.rename(columns={'Total FSI':'Total FSI (sqmtr)','Plot Area':'Plot Area (sqmtr)','Phases wise Commencement Count':'rera entry wise commencement count',
       'Phases wise Completion Count':'rera entry wise completion count','Total project Commenced':'Total projects Commenced','Other':'No. of others projects'})
    
    return combined_counts
final_df2=location(df)
excel_file_path = out('YoY_Location_wise.xlsx')
final_df2.to_excel(excel_file_path,index=False)
print('Finished processing location_wise_rera_code.py')

# =========================================
# --- FROM project_wise_rera_code.py ---
# =========================================


# from typing import final
# from unittest import result
import openpyxl
# pip install pandas
import pandas as pd
import ast




df=pd.read_excel(out("Total - Project cum RERA Entry.xlsx"))   #use this one





def proj(df):
    df['project_name_with_phases'] = df['rera_project (With RERA Entry)'].str.strip()
    df['project_name_with_phases'] = df['rera_project (With RERA Entry)'].str.lower()

    summery= df.groupby(['Index','project_name_with_phases']).agg({
        'Commencement date (As Per RERA) for RERA Entry': 'first',  
        'Completion date(As Per RERA) for RERA Entry': 'first',    # Get the first date per project
        'total_units': 'sum',  
        'sold_units_rera': 'sum' ,
        'max no sac floor': 'max',
        'building_wise_total_sold_units':'first',
        'Number of Sanctioned Floor':'first',
        'city_id': 'first',
        'loc_id': 'first',
        'proj_id': 'first'
    }).reset_index()
    summery

    index_map = df[['rera_project (With RERA Entry)', 'Index']].drop_duplicates(
        subset='rera_project (With RERA Entry)'
    ).set_index('rera_project (With RERA Entry)')['Index']



#final = pd.DataFrame(columns=['Index','project_name_with_phases', 'Building_name', 'Building_wise_Completion_date'])
    import pandas as pd
    data=[]
    # Iterate over the 'tower_completion' column
    for i, v in df['tower_completion'].items():
        da = ast.literal_eval(v)  # Safely convert string to dictionary
        project_details = df.loc[i, 'rera_project (With RERA Entry)']  # Get project name for the current row
        project_index = df.loc[i, 'Index']  # Get the index for the current row

        # Add each building's data as a new row
        for building_name, completion_date in da.items():
            data.append([project_index, project_details, building_name, completion_date])

    # Convert collected data to DataFrame
    final = pd.DataFrame(data, columns=['Index', 'rera_project (With RERA Entry)', 'Building_name', 'Building_wise_Completion_date'])

    # Print the final DataFrame
    print(final)

# %%

    # Initialize lists to store the extracted data
    building_names = []
    floor_counts = []
    project_names = []  # New list to store project_name_with_phases
    index=[]
    for i, v in df['Number of Sanctioned Floor'].items():
        if pd.notna(v):
            try:
                parsed_dict = ast.literal_eval(v)
                for building, floors in parsed_dict.items():
                    building_names.append(building)
                    floor_counts.append(floors)
                    project_names.append(df.loc[i, 'project_name_with_phases'])
                    index.append(df.loc[i, 'Index'])
            except (ValueError, SyntaxError):
                print(f"Skipping invalid entry at index {i}: {v}")

    # Create the DataFrame with Building Name, Floor Count, and project_name_with_phases
    result_df = pd.DataFrame({
        'rera_project (With RERA Entry)': project_names,
        'Building_name': building_names,
        'Building_wise_floor': floor_counts,
        'Index':index
    })





    result = pd.DataFrame(columns=[
        'Index', 'rera_project (With RERA Entry)', 'Commencement date (As Per RERA) for RERA Entry',
        'Completion date(As Per RERA) for RERA Entry', 'total_units',
        'sold_units_rera', 'max no sac floor', 'Building_name', 'Building_wise_total', 'Building_wise_sold',
    ])
    for i, v in summery.iterrows():
        proj = v['project_name_with_phases']
        
        
        try:
            data = ast.literal_eval(v['building_wise_total_sold_units'])
        except (ValueError, SyntaxError):
            print(f"Skipping invalid entry for Project: {proj} at index {i}")
            continue

        # Get details related to the project phase
        phase_details = {
            'Index': v['Index'],
            'project_name_with_phases': proj,
            'Commencement date (As Per RERA) for RERA Entry': v['Commencement date (As Per RERA) for RERA Entry'],
            'Completion date(As Per RERA) for RERA Entry': v['Completion date(As Per RERA) for RERA Entry'],
            'total_units': v['total_units'],
            'sold_units_rera': v['sold_units_rera'],
            'max no sac floor': v['max no sac floor']
        }

        # Ensure each building from the dictionary is captured
        for building_name, values in data.items():
            # Add building-specific data to the result DataFrame
            result = pd.concat(
                [result, pd.DataFrame([[
                    phase_details['Index'],
                    phase_details['project_name_with_phases'],
                    phase_details['Commencement date (As Per RERA) for RERA Entry'],
                    phase_details['Completion date(As Per RERA) for RERA Entry'],
                    phase_details['total_units'],
                    phase_details['sold_units_rera'],
                    phase_details['max no sac floor'],
                    building_name,
                    values[0] if len(values) > 0 else None,  # Building-wise total
                    values[1] if len(values) > 1 else None   # Building-wise sold
                ]], columns=result.columns)],
                ignore_index=True
            )
        
        # projects without building details are included
        if not data:
            result = pd.concat(
                [result, pd.DataFrame([[
                    phase_details['Index'],
                    phase_details['project_name_with_phases'],
                    phase_details['Commencement date (As Per RERA) for RERA Entry'],
                    phase_details['Completion date(As Per RERA) for RERA Entry'],
                    phase_details['total_units'],
                    phase_details['sold_units_rera'],
                    phase_details['max no sac floor'],
                    None,  # No building name
                    None,  # No building-wise total
                    None   # No building-wise sold
                ]], columns=result.columns)],
                ignore_index=True
            )




    result['rera_project (With RERA Entry)'] = result['rera_project (With RERA Entry)'].str.strip()
    result['Building_name'] = result['Building_name'].str.strip()
    final['rera_project (With RERA Entry)'] = final['rera_project (With RERA Entry)'].str.strip()
    final['Building_name'] = final['Building_name'].str.strip()
    result_df['rera_project (With RERA Entry)'] = result_df['rera_project (With RERA Entry)'].str.strip()
    result_df['Building_name'] =result_df['Building_name'].str.strip()

    # Convert to lowercase for consistent comparison
    result['rera_project (With RERA Entry)'] = result['rera_project (With RERA Entry)'].str.lower()
    result['Building_name'] = result['Building_name'].str.lower()
    final['rera_project (With RERA Entry)'] = final['rera_project (With RERA Entry)'].str.lower()
    final['Building_name'] = final['Building_name'].str.lower()
    result_df['rera_project (With RERA Entry)'] = result_df['rera_project (With RERA Entry)'].str.lower()
    result_df['Building_name'] = result_df['Building_name'].str.lower()



    merged_df = pd.merge(result, final[['Index','rera_project (With RERA Entry)', 'Building_name', 'Building_wise_Completion_date']], 
                     on=['Index','rera_project (With RERA Entry)', 'Building_name'], how='outer')





    final_merged_df = pd.merge(
        merged_df,
        result_df,
        on=['Index','rera_project (With RERA Entry)', 'Building_name'],
        how='outer'
    )

    final_merged_df


    # excel_file_path = out('phase_wise_building_details.xlsx')
    # final_merged_df.to_excel(excel_file_path,index=False)



    # df=pd.read_excel(r"Mumbai_phase_wise_building_details1.xlsx")
#df['Combined'] = df.apply(lambda row: '--|--'.join(row.astype(str)), axis=1)

# %%
    dataframe = pd.DataFrame()
    count=0
    for idx in final_merged_df['Index'].unique()[:]:
        temp_df = final_merged_df[final_merged_df['Index']==idx]
        # break
        # Perform operations on temp_df

        # groupby temp_df for index and rera_project (With RERA Entry)

        temp_df_grouped = temp_df.groupby(['Index','rera_project (With RERA Entry)'])
        # Perform operations on temp_df_grouped
        # for ist grups:
        dictionary={"Phase Details":[],"Building Details":[]}
        final_dict = []
        for name, group in temp_df_grouped:
            # Perform operations on group
            temp_df2 = temp_df[(temp_df['Index']==name[0])&(temp_df['rera_project (With RERA Entry)']==name[1])]
            # Perform operations on temp_df2
            dictionary = {"Phase Details":[],"Building Details":[]}
            phase_details = temp_df2[['Index', 'rera_project (With RERA Entry)',
        'Commencement date (As Per RERA) for RERA Entry',
        'Completion date(As Per RERA) for RERA Entry', 'total_units',
        'sold_units_rera', 'max no sac floor']].iloc[0].tolist()
            dictionary['Phase Details']=phase_details
            for index, row in temp_df2.iterrows():
                building_details = temp_df2[['Building_name','Building_wise_total', 'Building_wise_sold','Building_wise_floor','Building_wise_Completion_date']].loc[index].tolist()
    
    # Convert any numpy types to Python native types
                converted_details = []
                for item in building_details:
                    if hasattr(item, 'item'):  # Check if it's a numpy type
                        converted_details.append(item.item())  # Convert to Python native type
                    else:
                        converted_details.append(item)
    
                dictionary['Building Details'].append(converted_details)

            final_dict.append(dictionary)
        # break


        dataframe.loc[count,'Index']=idx
        dataframe.loc[count,'rera_entry_info']=str(final_dict)
        count+=1


    dataframe['Index']=dataframe['Index'].astype(int)
    dataframe['Index']=dataframe['Index'].astype(int)



    # excel_file_path = out('phase_info.xlsx')
    # dataframe.to_excel(excel_file_path,index=False)


    # # RERA info should in 1 line for all projects

# %%
    import pandas as pd

    # rera=pd.read_excel(r"Output_of_adb2/Mumbai_rera_simplified_sample(original).xlsx")
    # print(rera.columns)



    def aggregate_range(values):
        # Remove NaN values and filter out empty values
        values = [v for v in values if pd.notna(v) and v != '']
        
        if len(values) == 0:  # If no range available, return blank
            return ""
        elif len(values) == 1:  # If only one range, return as it is
            return values[0]
        else:
            # If there are multiple ranges, find the min and max from the ranges
            min_value = float('inf')
            max_value = float('-inf')

            # Loop through the ranges and extract the min and max values
            for value in values:
                # Assuming the format is 'min - max'
                try:
                    if isinstance(value, str) and ' - ' in value:
                        min_range, max_range = value.split(' - ')
                        min_value = min(min_value, float(min_range))
                        max_value = max(max_value, float(max_range))
                    else:
                        continue
                except ValueError:
                    continue  # Skip invalid ranges if any
                
            # Return the final min-max range
            return f"{min_value} - {max_value}"
    aggregation_rules = {'city': 'first', 'city_id': 'first', 'loc_id': 'first', 'proj_id': 'first',
        'rera_project (With RERA Entry)': lambda x: list(x), 'rera_location':'first',
        'organization_individual': lambda x: list(x), 'project_lat':'first', 'Project_lng':'first', 'project_type':'first',
        'RERA Entry count':'first', 'Total Block Count':'sum', 'tower_completion': lambda x: list(x),
        'Commencement date (As Per RERA) for RERA Entry': lambda x: list(x),
        'Final Commencement date of the Project': 'first',
        'Completion date(As Per RERA) for RERA Entry': lambda x: list(x),
        'Final Completion date of the Project': 'first',
        'building_wise_total_sold_units': lambda x: list(x), 'Number of Sanctioned Floor': lambda x: list(x),
        'bhk_wise_total_sold': lambda x: list(x), 'carpet_wise_total_sold_units': lambda x: list(x),
        'Commencement quarter': lambda x: list(x), 'total_units':'sum', 'sold_units_rera':'sum',
        'Total Carpet area supplied (sqmtr)':'sum',
        'Total Carpet area consumed (sqmtr) - RERA':'sum', 'Residential Share (in %)':'mean',
        'Commercial Share (in %)':'mean', 'Others Share (in %)':'mean', 'min no sac floor':'mean',
        'max no sac floor':'mean', 'Total FSI (sqmtr)':'sum', 'Plot Area (sqmtr)':'sum',
        'Flat Total':'sum', 'Flat Sold - RERA':'sum','Flat Unsold - RERA':'sum', 'Shop Total':'sum', 'Shop Sold - RERA':'sum','Shop Unsold - RERA':'sum',
        'Office Total':'sum', 'Office Sold - RERA':'sum','Office Unsold - RERA':'sum' ,'Others Total':'sum', 'Others Sold - RERA':'sum','Others Unsold - RERA':'sum',
        '<1BHK Total':'sum', '<1BHK Sold - RERA':'sum','<1BHK Unsold - RERA':'sum', '1BHK Total':'sum', '1BHK Sold - RERA':'sum','1BHK Unsold - RERA':'sum',
        '1.5BHK Total':'sum', '1.5BHK Sold - RERA':'sum','1.5BHK Unsold - RERA':'sum', '2BHK Total':'sum', '2BHK Sold - RERA':'sum','2BHK Unsold - RERA':'sum',
         '2.25BHK Total':'sum', '2.25BHK Sold - RERA':'sum','2.25BHK Unsold - RERA':'sum', 
        '2.5BHK Total':'sum',
        '2.5BHK Sold - RERA':'sum', '2.5BHK Unsold - RERA':'sum', 
         '2.75BHK Total':'sum', '2.75BHK Sold - RERA':'sum', '2.75BHK Unsold - RERA':'sum',
        '3BHK Total':'sum',       '3BHK Sold - RERA':'sum', '3BHK Unsold - RERA':'sum','>3BHK Total':'sum', '>3BHK Sold - RERA':'sum','>3BHK Unsold - RERA':'sum',# '4BHK Total':'sum',
        'UNDEFINED FLATS Total':'sum', 'UNDEFINED FLATS Sold - RERA':'sum',# 'OTHERS Unsold - RERA':'sum',  
        # 'SHOP Total':'sum','SHOP Sold - RERA':'sum','SHOP Unsold - RERA':'sum', 'OFFICE Total':'sum', 'OFFICE Sold - RERA':'sum','OFFICE Unsold - RERA':'sum', 
        # 'OTHERS Total':'sum', 'OTHERS Sold - RERA':'sum','OTHERS Unsold - RERA':'sum',
        '<1BHK ca range (in sqmt.)': aggregate_range, '1BHK ca range (in sqmt.)': aggregate_range,
        '1.5BHK ca range (in sqmt.)': aggregate_range, '2BHK ca range (in sqmt.)': aggregate_range,
       '2.25BHK ca range (in sqmt.)': aggregate_range, 
            '2.5BHK ca range (in sqmt.)': aggregate_range,
         '2.75BHK ca range (in sqmt.)': aggregate_range, 
        '3BHK ca range (in sqmt.)': aggregate_range,
        '>3BHK ca range (in sqmt.)': aggregate_range,    
        'UNDEFINED FLATS ca range (in sqmt.)': aggregate_range,
        'SHOP ca range (in sqmt.)': aggregate_range, 'OFFICE ca range (in sqmt.)': aggregate_range,
        'OTHERS ca range (in sqmt.)': aggregate_range,
        'Carpet area range (whole project)': aggregate_range,
        '1.5BHK_Carpet_area_consumed_RERA':'sum', '1BHK_Carpet_area_consumed_RERA':'sum', '<1BHK_Carpet_area_consumed_RERA':'sum', '2.25BHK_Carpet_area_consumed_RERA':'sum',
        '2.5BHK_Carpet_area_consumed_RERA':'sum','2.75BHK_Carpet_area_consumed_RERA':'sum', 
        '2BHK_Carpet_area_consumed_RERA':'sum', '>3BHK_Carpet_area_consumed_RERA':'sum',
        '3BHK_Carpet_area_consumed_RERA':'sum',  
        'UNDEFINED FLATS_Carpet_area_consumed_RERA':'sum',
        #'UNDEFINED OTHERS_Carpet_area_consumed_RERA':'sum', 'OFFICE_Carpet_area_consumed_RERA':'sum' ,'SHOP_Carpet_area_consumed_RERA':'sum', 
        '1.5BHK_Carpet_area_supplied_RERA':'sum', 
        '1BHK_Carpet_area_supplied_RERA':'sum', '<1BHK_Carpet_area_supplied_RERA':'sum', '2.25BHK_Carpet_area_supplied_RERA':'sum',
        '2.5BHK_Carpet_area_supplied_RERA':'sum', 
        '2.75BHK_Carpet_area_supplied_RERA':'sum', 
        '2BHK_Carpet_area_supplied_RERA':'sum', '>3BHK_Carpet_area_supplied_RERA':'sum', '3BHK_Carpet_area_supplied_RERA':'sum', 
        'UNDEFINED FLATS_Carpet_area_supplied_RERA':'sum',
        #'UNDEFINED OTHERS_Carpet_area_supplied_RERA':'sum', 'OFFICE_Carpet_area_supplied_RERA':'sum', 'SHOP_Carpet_area_supplied_RERA':'sum',
        'Office_Carpet_area_consumed_RERA':'sum', 
        'Others_Carpet_area_consumed_RERA':'sum', 'Shop_Carpet_area_consumed_RERA':'sum', 'Flat_Carpet_area_consumed_RERA':'sum', 'Office_Carpet_area_supplied_RERA':'sum', 
        'Others_Carpet_area_supplied_RERA':'sum', 'Shop_Carpet_area_supplied_RERA':'sum', 'Flat_Carpet_area_supplied_RERA':'sum', 'Total Carpet area supplied (sqmtr)':'sum', 
        'Total Carpet area consumed (sqmtr) - RERA':'sum'
    }


    aggregated_df = df.groupby(['Index', 'rera_project']).agg(aggregation_rules).reset_index()
    # Save the aggregated result to a new file
    # aggregated_df.to_csv('aggregated_output.csv', index=False)
    aggregated_df=aggregated_df.merge(dataframe,on='Index',how='left')
#

# %%
    columns_to_delete = ['tower_completion', 'Commencement date (As Per RERA) for RERA Entry', 'Completion date(As Per RERA) for RERA Entry','building_wise_total_sold_units','Number of Sanctioned Floor','bhk_wise_total_sold','carpet_wise_total_sold_units','Commencement quarter']  # replace with actual names
    aggregated_df.drop(columns=columns_to_delete, inplace=True)

    aggregated_df.rename(columns={
        'Final Commencement date of the Project': 'Commencement date',
        'Final Completion date of the Project': 'Completion date'
    }, inplace=True)


    # excel_file_path = r'C:\Users\user\Downloads\Project_wise RERA_summery.xlsx'
    # aggregated_df.to_excel(excel_file_path, index=False)
  
    return aggregated_df
final_df1=proj(df)




df = INPUT_GRAND_EXCEL.copy()
def generate_tower_bhk_inventory(df):
    
    import pandas as pd
    import ast
    import re
    from collections import defaultdict

    # =====================================================
    # PART 1 → Extract Structured Rows
    # =====================================================

    final_rows = []

    for _, row in df.iterrows():

        input_index = row["index"]
        bhk_column = row["project_wise_bhk_info"]
        building_column = row["building_wise_total_sold_units"]

        if pd.isna(bhk_column) or pd.isna(building_column):
            continue

        try:
            building_clean = building_column.replace("''", "'")
            building_data = ast.literal_eval(building_clean)

            for project_name, building_block in building_data.items():

                building_string = building_block[0][0]
                building_string = building_string.replace("''", "'")
                building_dict = ast.literal_eval(building_string)
                building_names = list(building_dict.keys())

                bhk_clean = bhk_column.replace("''", "'")
                bhk_data = ast.literal_eval(bhk_clean)

                if project_name not in bhk_data:
                    continue

                nested_string = bhk_data[project_name][0]
                bhk_list = ast.literal_eval(nested_string)

                for building_name, bhk_string in zip(building_names, bhk_list):

                    bhk_string = bhk_string.replace("\\'", "'")
                    bhk_string = bhk_string.replace("''", "'")

                    bhk_string = re.sub(r"\{\s*'?\s*:\s*\{", "{'Other': {", bhk_string)
                    bhk_string = re.sub(r",\s*'?\s*:\s*\{", ", 'Other': {", bhk_string)

                    bhk_dict = ast.literal_eval(bhk_string)

                    for bhk_type, values in bhk_dict.items():

                        bhk_type_clean = str(bhk_type).strip()
                        if bhk_type_clean == "" or bhk_type_clean == ":":
                            bhk_type_clean = "Other"

                        final_rows.append({
                            "Index": input_index,
                            "Project Name": project_name,
                            "Tower": building_name,
                            "BHK": bhk_type_clean,
                            "Total Units": values.get("total", 0),
                            "Sold Units": values.get("sold", 0),
                            "Carpet_Area_Sqmt": values.get("avg_area", None)
                        })

        except Exception:
            continue

    final_df = pd.DataFrame(final_rows)

    if final_df.empty:
        return pd.DataFrame(columns=["Index", "Inventory_Dictionary"])

    # =====================================================
    # PART 2 → Aggregate Tower + BHK
    # =====================================================

    final_df["BHK"] = (
        final_df["BHK"]
        .astype(str)
        .str.upper()
        .str.replace(" ", "", regex=False)
    )

    grouped = (
        final_df.groupby(
            ["Index", "Project Name", "Tower", "BHK"]
        )
        .agg(
            Total_Units=("Total Units", "sum"),
            Sold_Units=("Sold Units", "sum"),
            Min_Area=("Carpet_Area_Sqmt", "min"),
            Max_Area=("Carpet_Area_Sqmt", "max"),
        )
        .reset_index()
    )

    grouped["Carpet_Range"] = (
        grouped["Min_Area"].round(2).astype(str)
        + "-"
        + grouped["Max_Area"].round(2).astype(str)
    )

    # =====================================================
    # PART 3 → Create Dictionary Per Index
    # =====================================================

    project_dict = {}

    for idx, group in grouped.groupby("Index"):

        tower_dict = defaultdict(lambda: defaultdict(dict))

        for _, row in group.iterrows():

            tower = row["Tower"]
            bhk = row["BHK"]
            cr = row["Carpet_Range"]

            tower_dict[tower][bhk][cr] = [
                int(row["Total_Units"]),
                int(row["Sold_Units"])
            ]

        project_dict[idx] = {
            t: dict(bhk_dict)
            for t, bhk_dict in tower_dict.items()
        }

    # =====================================================
    # FINAL OUTPUT
    # =====================================================

    final_inventory_df = pd.DataFrame({
        "Index": list(project_dict.keys()),
        "Inventory_Dictionary": list(project_dict.values())
    })

    return final_inventory_df


final_output = generate_tower_bhk_inventory(df)

print(final_output.head())
final_output=final_df1.merge(final_output,on='Index',how='left')




# df = pd.read_excel(r"D:\vs_project_search_engine\rera_making_db2_adb2\input\Pune RERA GRAND EXCEL VERSION 9.xlsx")
def generate_inventory_dictionary(df):
    
    import pandas as pd
    import numpy as np
    import ast
    import re
    from collections import defaultdict

    # ---------------------------------------------
    # PART 1 → Extract structured rows
    # ---------------------------------------------
    final_rows = []

    for _, row in df.iterrows():

        input_index = row["index"]
        bhk_column = row["project_wise_bhk_info"]
        building_column = row["building_wise_total_sold_units"]

        if pd.isna(bhk_column) or pd.isna(building_column):
            continue

        try:
            # -------- Extract Building Names --------
            building_clean = building_column.replace("''", "'")
            building_data = ast.literal_eval(building_clean)

            for project_name, building_block in building_data.items():

                building_string = building_block[0][0]
                building_string = building_string.replace("''", "'")
                building_dict = ast.literal_eval(building_string)
                building_names = list(building_dict.keys())

                # -------- Extract BHK Info --------
                bhk_clean = bhk_column.replace("''", "'")
                bhk_data = ast.literal_eval(bhk_clean)

                if project_name not in bhk_data:
                    continue

                nested_string = bhk_data[project_name][0]
                bhk_list = ast.literal_eval(nested_string)

                # -------- Match Building ↔ BHK --------
                for building_name, bhk_string in zip(building_names, bhk_list):

                    bhk_string = bhk_string.replace("\\'", "'")
                    bhk_string = bhk_string.replace("''", "'")

                    # Fix empty key
                    bhk_string = re.sub(r"\{\s*'?\s*:\s*\{", "{'Other': {", bhk_string)
                    bhk_string = re.sub(r",\s*'?\s*:\s*\{", ", 'Other': {", bhk_string)

                    bhk_dict = ast.literal_eval(bhk_string)

                    for bhk_type, values in bhk_dict.items():

                        bhk_type_clean = str(bhk_type).strip()
                        if bhk_type_clean == "" or bhk_type_clean == ":":
                            bhk_type_clean = "Other"

                        final_rows.append({
                            "Index": input_index,
                            "Project_Name": project_name,
                            "Tower": building_name,
                            "BHK": bhk_type_clean,
                            "Total_Units": values.get("total", 0),
                            "Sold_Units": values.get("sold", 0),
                            "Carpet_Area_Sqmt": values.get("avg_area", None)
                        })

        except Exception:
            continue

    final_df = pd.DataFrame(final_rows)

    if final_df.empty:
        return pd.DataFrame(columns=["Index", "Inventory_Dictionary"])

    final_df["Carpet_Area_Sqft"] = final_df["Carpet_Area_Sqmt"] * 10.7639

    # ---------------------------------------------
    # PART 2 → Cleaning + Range + Aggregation
    # ---------------------------------------------
    df2 = final_df.copy()

    df2["BHK"] = df2["BHK"].astype(str).str.strip().str.upper()
    df2.loc[~df2["BHK"].str.contains("BHK"), "BHK"] = "Undefined"

    def create_ranges(project_df):

        min_area = project_df["Carpet_Area_Sqft"].min()
        max_area = project_df["Carpet_Area_Sqft"].max()

        start = int(np.floor(min_area / 50) * 50)
        end = int(np.ceil(max_area / 50) * 50) + 50

        bins = np.arange(start, end, 50)

        labels = [
            f"{int(bins[i])}-{int(bins[i+1])}"
            for i in range(len(bins)-1)
        ]

        project_df["Carpet_Range"] = pd.cut(
            project_df["Carpet_Area_Sqft"],
            bins=bins,
            labels=labels,
            right=False
        )

        return project_df

    # Group by Index, Project_Name, and Tower to calculate carpet area ranges per phase
    df2 = df2.groupby(
        ["Index", "Project_Name", "Tower"],
        group_keys=True  # Keep keys in index to preserve them
    ).apply(create_ranges, include_groups=False).reset_index(level=[0, 1, 2])


    result = (
        df2.groupby(
            ["Index", "Project_Name", "Tower", "BHK", "Carpet_Range"]
        )
        .agg(
            Total_Units=("Total_Units", "sum"),
            Sold_Units=("Sold_Units", "sum")
        )
        .reset_index()
    )

    result["Unsold_Units"] = (
        result["Total_Units"] - result["Sold_Units"]
    ).clip(lower=0)

    result = result.sort_values(
        ["Index", "Project_Name", "Tower", "BHK", "Carpet_Range"]
    )

    # ---------------------------------------------
    # PART 3 → Dictionary Creation
    # ---------------------------------------------
    project_dict = {}

    for idx, group in result.groupby("Index"):

        tower_dict = defaultdict(lambda: defaultdict(dict))

        for _, row in group.iterrows():

            tower = row["Tower"]
            bhk = row["BHK"]
            cr = str(row["Carpet_Range"])

            tower_dict[tower][bhk][cr] = [
                int(row["Total_Units"]),
                int(row["Sold_Units"]),
                int(row["Unsold_Units"])
            ]

        project_dict[idx] = {
            t: {b: dict(r) for b, r in bhk_dict.items()}
            for t, bhk_dict in tower_dict.items()
        }

    # ---------------------------------------------
    # Final Output
    # ---------------------------------------------
    final_inventory_df = pd.DataFrame({
        "Index": list(project_dict.keys()),
        "Inventory_Dictionary": list(project_dict.values())
    })

    return final_inventory_df
final_dict = generate_inventory_dictionary(df)
print('final_dict_col',final_dict.columns)
print('final_output_col',final_output.columns)
final_output=final_output.merge(final_dict,on='Index',how='left')
final_output.to_excel(out("Project_wise_RERA_summary.xlsx"), index=False)

print('Finished processing project_wise_rera_code.py')

# =========================================
# --- FROM qoq.py ---
# =========================================


import pandas as pd

df=pd.read_excel(out("Total - Project cum RERA Entry.xlsx"))
def qoq(df):
    import pandas as pd


    df['Commencement date (As Per RERA) for RERA Entry'] = pd.to_datetime(df['Commencement date (As Per RERA) for RERA Entry'], format='%d/%m/%Y', errors='coerce')
    df['Completion date(As Per RERA) for RERA Entry'] = pd.to_datetime(df['Completion date(As Per RERA) for RERA Entry'], format='%d/%m/%Y', errors='coerce')

    df_oldest_commencement = df.groupby(['Index', 'city', 'city_id', 'loc_id', 'rera_location', 'rera_project'])['Commencement date (As Per RERA) for RERA Entry'].min().reset_index()
    df = pd.merge(df, df_oldest_commencement, on=['Index', 'city', 'city_id', 'loc_id', 'rera_location', 'rera_project'], suffixes=('', '_oldest'))
    df['Commencement Year'] = df['Commencement date (As Per RERA) for RERA Entry_oldest'].dt.year
    df['Commencement Quarter'] = df['Commencement date (As Per RERA) for RERA Entry_oldest'].dt.quarter
    #df['Commencement Quarter']= df.apply(lambda x: f"Q{x['Commencement Quarter']}-{x['Commencement Year']}", axis=1)
    print('Commencement Quarter:', df['Commencement Quarter'].unique())

    df_newest_completion = df.groupby(['Index', 'city', 'city_id', 'loc_id', 'rera_location', 'rera_project'])['Completion date(As Per RERA) for RERA Entry'].max().reset_index()
    df = pd.merge(df, df_newest_completion, on=['Index', 'city', 'city_id', 'loc_id', 'rera_location', 'rera_project'], suffixes=('', '_newest'))
    df['Completion Year'] = df['Completion date(As Per RERA) for RERA Entry_newest'].dt.year
    df['Completion Quarter'] = df['Completion date(As Per RERA) for RERA Entry_newest'].dt.quarter
    #df['Completion Quarter'] = df.apply(lambda x: f"Q{x['Completion Quarter']}-{x['Completion Year']}", axis=1)
    print('Completion Quarter:', df['Completion Quarter'].unique())

    commencement_counts = df.groupby(['city', 'city_id', 'loc_id', 'rera_location', 'Commencement Year', 'Commencement Quarter'])['Index'].nunique().reset_index(name='Total project Commenced')
    completion_counts = df.groupby(['city', 'city_id', 'loc_id', 'rera_location', 'Completion Year', 'Completion Quarter'])['Index'].nunique().reset_index(name='Completion Count by project')
    

    commencement_counts['Quarter'] = commencement_counts.apply(lambda x: f"Q{x['Commencement Quarter']}-{x['Commencement Year']}", axis=1)
    completion_counts['Quarter'] = completion_counts.apply(lambda x: f"Q{x['Completion Quarter']}-{x['Completion Year']}", axis=1)
    print(commencement_counts['Quarter'].unique())
    print(completion_counts['Quarter'].unique())
    combined_counts = pd.merge(commencement_counts[['city', 'city_id', 'loc_id', 'rera_location', 'Quarter', 'Total project Commenced']],
                            completion_counts[['city', 'city_id', 'loc_id', 'rera_location', 'Quarter', 'Completion Count by project']],
                            on=['city', 'city_id', 'loc_id', 'rera_location', 'Quarter'], how='outer')
    combined_counts[['Total project Commenced', 'Completion Count by project']] = combined_counts[['Total project Commenced', 'Completion Count by project']].fillna(0).astype(int)
    # print(combined_counts)
    # print(combined_counts.columns.tolist())

    df['Commencement Year'] = pd.to_datetime(df['Commencement date (As Per RERA) for RERA Entry'], errors='coerce').dt.year
    df['Commencement Quarter'] = pd.to_datetime(df['Commencement date (As Per RERA) for RERA Entry'], errors='coerce').dt.quarter

    # Create Quarter in the format "Qx-Year"
    df['Quarter'] = df.apply(lambda x: f"Q{x['Commencement Quarter']}-{x['Commencement Year']}", axis=1)
    valid_floor_data = df[df['max no sac floor'].notna() & (df['max no sac floor'] > 0)]

    floor_counts = df[df['max no sac floor'] > 0].groupby(['city', 'city_id', 'loc_id', 'rera_location', 'Quarter'])['max no sac floor'].apply(lambda x: x[x > 0].mean()).reset_index()#.mean().reset_index()

    # Rename columns for clarity
    floor_counts = floor_counts.rename(columns={
        'Commencement Quarter': 'Quarter', 
        'max no sac floor': 'Average Floor Count'
    })

    # Merge the average floor count with the combined DataFrame
    combined_counts = pd.merge(combined_counts, floor_counts, on=['city', 'city_id', 'loc_id', 'rera_location', 'Quarter'], how='outer')
    print('unique_quarters in combined_counts:', combined_counts['Quarter'].unique())

    # Fill NaN values with 0 and convert to integer
    combined_counts['Average Floor Count'] = combined_counts['Average Floor Count'].fillna(0).astype(int)



    df['Commencement date (As Per RERA) for RERA Entry'] = pd.to_datetime(
    df['Commencement date (As Per RERA) for RERA Entry'], 
    format='%d/%m/%Y',  # Ensure correct format
    errors='coerce'
    )
    df['Completion date(As Per RERA) for RERA Entry'] = pd.to_datetime(
        df['Completion date(As Per RERA) for RERA Entry'], 
        
        format='%d/%m/%Y',  # Ensure correct format
        errors='coerce'
    )
    df['Commencement Year'] = df['Commencement date (As Per RERA) for RERA Entry'].dt.year
    df['Commencement Quarter'] = df['Commencement date (As Per RERA) for RERA Entry'].dt.quarter
    df['Completion Year'] = df['Completion date(As Per RERA) for RERA Entry'].dt.year
    df['Completion Quarter'] = df['Completion date(As Per RERA) for RERA Entry'].dt.quarter
    df['Quarter'] = df.apply(lambda x: f"Q{x['Commencement Quarter']}-{x['Commencement Year']}", axis=1)

    for bhk_type in [  'Flat Total', 'Flat Sold - RERA', 'Shop Total', 'Shop Sold - RERA', 'Office Total', 'Office Sold - RERA',
    'Others Total', 'Others Sold - RERA', #'OTHERS Total', 'OTHERS Sold - RERA',
    '1BHK Total', '1BHK Sold - RERA', '2BHK Total', '2BHK Sold - RERA', '3BHK Total', '3BHK Sold - RERA',
    #'4BHK Total', '4BHK Sold - RERA', 
                 #'SHOP Total', 'SHOP Sold - RERA', 'OFFICE Total', 'OFFICE Sold - RERA',
    '<1BHK Total', '<1BHK Sold - RERA', '1.5BHK Total', '1.5BHK Sold - RERA', '2.5BHK Total', 
                 '2.5BHK Sold - RERA', '2.25BHK Total', '2.25BHK Sold - RERA', '2.75BHK Total', '2.75BHK Sold - RERA',
                 '>3BHK Total',
    '>3BHK Sold - RERA', 
    'UNDEFINED FLATS Total', 'UNDEFINED FLATS Sold - RERA', 'Total FSI (sqmtr)', 'Plot Area (sqmtr)',
    'Total Carpet area supplied (sqmtr)', 'Total Carpet area consumed (sqmtr) - RERA',
    '1.5BHK_Carpet_area_consumed_RERA', '1BHK_Carpet_area_consumed_RERA', '<1BHK_Carpet_area_consumed_RERA', '2.25BHK_Carpet_area_consumed_RERA', 
                 '2.5BHK_Carpet_area_consumed_RERA', '2.75BHK_Carpet_area_consumed_RERA', 
                 '2BHK_Carpet_area_consumed_RERA', 
                 '>3BHK_Carpet_area_consumed_RERA', '3BHK_Carpet_area_consumed_RERA',
                 'UNDEFINED FLATS_Carpet_area_consumed_RERA', #'OTHERS_Carpet_area_consumed_RERA','OFFICE_Carpet_area_consumed_RERA', 'SHOP_Carpet_area_consumed_RERA', 
                 '1.5BHK_Carpet_area_supplied_RERA', 
                 '1BHK_Carpet_area_supplied_RERA', '<1BHK_Carpet_area_supplied_RERA', '2.25BHK_Carpet_area_supplied_RERA', 
                 '2.5BHK_Carpet_area_supplied_RERA', '2.75BHK_Carpet_area_supplied_RERA', 
                 '2BHK_Carpet_area_supplied_RERA',
                 '>3BHK_Carpet_area_supplied_RERA', '3BHK_Carpet_area_supplied_RERA',
                 'UNDEFINED FLATS_Carpet_area_supplied_RERA', #'OTHERS_Carpet_area_supplied_RERA', 'OFFICE_Carpet_area_supplied_RERA', 'SHOP_Carpet_area_supplied_RERA', 
                 'Office_Carpet_area_consumed_RERA', 
                 'Others_Carpet_area_consumed_RERA', 'Shop_Carpet_area_consumed_RERA', 'Flat_Carpet_area_consumed_RERA', 
                 'Office_Carpet_area_supplied_RERA', 'Others_Carpet_area_supplied_RERA', 'Shop_Carpet_area_supplied_RERA', 
                 'Flat_Carpet_area_supplied_RERA']:
        # Sum values of the current BHK type
        bhk_counts = df.groupby(['city', 'city_id', 'loc_id', 'rera_location', 'Quarter'])[bhk_type].sum().reset_index()
    
    # Rename columns for clarity
    #bhk_counts = bhk_counts.rename(columns={'Commencement Year': 'Quarter', bhk_type: f'{bhk_type}'})
        bhk_counts = bhk_counts.rename(columns={bhk_type: f'{bhk_type}'})
    # Merge the BHK counts with the combined DataFrame
        combined_counts = pd.merge(combined_counts, bhk_counts, on=['city', 'city_id', 'loc_id', 'rera_location', 'Quarter'], how='outer')

    # combined_counts

    df['Commencement Year'] = pd.to_datetime(df['Commencement date (As Per RERA) for RERA Entry'], errors='coerce').dt.year
    df['Commencement Quarter'] = pd.to_datetime(df['Commencement date (As Per RERA) for RERA Entry'], errors='coerce').dt.quarter
    df['Commencement Quarter'] = df.apply(lambda x: f"Q{x['Commencement Quarter']}-{x['Commencement Year']}", axis=1)
    commencement_counts = commencement_counts.rename(columns={
        'Commencement Year': 'Year', 
        'Commencement Quarter': 'Quarter'
    })

    unsold_mappings = {
        'Flat Total': 'Flat Sold - RERA', 'Shop Total': 'Shop Sold - RERA', 'Office Total': 'Office Sold - RERA', 'Others Total': 'Others Sold - RERA',
        '1BHK Total': '1BHK Sold - RERA', '2BHK Total': '2BHK Sold - RERA', '3BHK Total': '3BHK Sold - RERA', #'4BHK Total': '4BHK Sold - RERA',
        #'SHOP Total': 'SHOP Sold - RERA', 'OFFICE Total': 'OFFICE Sold - RERA'
        '<1BHK Total': '<1BHK Sold - RERA', '1.5BHK Total': '1.5BHK Sold - RERA',
        '2.5BHK Total': '2.5BHK Sold - RERA','2.25BHK Total':'2.25BHK Sold - RERA','2.75BHK Total':'2.75BHK Sold - RERA',
        '>3BHK Total': '>3BHK Sold - RERA', #'4.5BHK Total': '4.5BHK Sold - RERA',
        #'5BHK Total': '5BHK Sold - RERA','5.5BHK Total':'5.5BHK Sold - RERA','6BHK Total':'6BHK Sold - RERA','8BHK Total':'8BHK Sold - RERA', '9BHK Total':	'9BHK Sold - RERA',	'12BHK Total':	'12BHK Sold - RERA',
    'UNDEFINED FLATS Total': 'UNDEFINED FLATS Sold - RERA'#,'OTHERS Total':'OTHERS Sold - RERA'
    }
    unsold_counts = pd.DataFrame()

    for total_type, sold_type in unsold_mappings.items():
        
        total_counts = df.groupby(['city', 'city_id', 'loc_id', 'rera_location', 'Commencement Quarter'])[total_type].sum().reset_index()
        sold_counts = df.groupby(['city', 'city_id', 'loc_id', 'rera_location', 'Commencement Quarter'])[sold_type].sum().reset_index()
        
        # Rename columns for merging
        total_counts = total_counts.rename(columns={'Commencement Quarter': 'Quarter', total_type: 'Total'})
        sold_counts = sold_counts.rename(columns={'Commencement Quarter': 'Quarter', sold_type: 'Sold'})
            
        unsold = pd.merge(total_counts, sold_counts, on=['city', 'city_id', 'loc_id', 'rera_location', 'Quarter'], how='outer')
        unsold['Unsold'] = unsold['Total'] - unsold['Sold']    
        # Select relevant columns and rename for clarity
        unsold = unsold[['city', 'city_id', 'loc_id', 'rera_location', 'Quarter', 'Unsold']]
        unsold = unsold.rename(columns={'Unsold': f'{total_type} Unsold'})
        
        # Merge unsold data with the main unsold_counts DataFrame
        if unsold_counts.empty:
            unsold_counts = unsold
        else:
            unsold_counts = pd.merge(unsold_counts, unsold, on=['city', 'city_id', 'loc_id', 'rera_location', 'Quarter'], how='outer')

    combined_counts['Quarter'] = combined_counts['Quarter'].astype(str)
    unsold_counts['Quarter'] = unsold_counts['Quarter'].astype(str)
    combined_counts = pd.merge(combined_counts, unsold_counts, on=['city', 'city_id', 'loc_id', 'rera_location', 'Quarter'], how='outer')
    # combined_counts



    df['Commencement Quarter'] = pd.to_datetime(df['Commencement date (As Per RERA) for RERA Entry'], errors='coerce').dt.quarter
    df['Commencement Year'] = pd.to_datetime(df['Commencement date (As Per RERA) for RERA Entry'], errors='coerce').dt.year
    df['Commencement Quarter'] = df.apply(lambda x: f"Q{x['Commencement Quarter']}-{x['Commencement Year']}", axis=1)

    df['Completion Quarter'] = pd.to_datetime(df['Completion date(As Per RERA) for RERA Entry'], errors='coerce').dt.quarter
    df['Completion Year'] = pd.to_datetime(df['Completion date(As Per RERA) for RERA Entry'], errors='coerce').dt.year
    df['Completion Quarter'] = df.apply(lambda x: f"Q{x['Completion Quarter']}-{x['Completion Year']}", axis=1)

    # Grouping for Phases wise Commenced Count
    phase_counts = (
        df.groupby(['city', 'city_id', 'loc_id', 'rera_location', 'Commencement Quarter'])['rera_project (With RERA Entry)']
        .size()
        .reset_index(name='Phases wise Commenced Count')
        .rename(columns={'Commencement Quarter': 'Quarter'})
    )

    # Grouping for Phases wise Completion Count
    compl_phase_counts = (
        df.groupby(['city', 'city_id', 'loc_id', 'rera_location', 'Completion Quarter'])['rera_project (With RERA Entry)']
        .size()
        .reset_index(name='Phases wise Completion Count')
        .rename(columns={'Completion Quarter': 'Quarter'})
    )

    # Merge `phase_counts` into `combined_counts`
    combined_counts = pd.merge(combined_counts,phase_counts,on=['city', 'city_id', 'loc_id', 'rera_location', 'Quarter'],how='outer')

    # Merge `compl_phase_counts` into the updated `combined_counts`
    combined_counts = pd.merge(combined_counts,compl_phase_counts, on=['city', 'city_id', 'loc_id', 'rera_location', 'Quarter'], how='outer')

    # Fill NaN values with 0 for any missing counts
    combined_counts.fillna(0, inplace=True)
    # Convert all numeric columns to integers
    numeric_columns = combined_counts.select_dtypes(include=['float', 'int']).columns
    combined_counts[numeric_columns] = combined_counts[numeric_columns].astype(int)

    import pandas as pd
    import openpyxl

    # file_path = r"C:\Users\user\Downloads\Mumbai_rera_simplified_sample(original).xlsx"
    # df = pd.read_excel(file_path, sheet_name='Total - Project cum RERA Entry')
    #df=pd.read_excel(r"C:\Users\user\Downloads\Thane_rera_summary_2025_VER2.xlsx",sheet_name='Total - Project cum RERA Entry')
    # Fill merged cells with the top-left value (handling merged cells manually)
    # file_path=pd.read_excel(r"D:\vs_project_search_engine\rera_making_db2_adb2\Mumbai_rera_simplified_sample(original).xlsx")
    # file_path =r"Output_of_adb2/Mumbai_rera_simplified_sample(original).xlsx"
    # df=file_path.copy()
    df.ffill(inplace=True) # Fill missing values by forward filling

    # Filter out rows where 'Commencement quarter' is 'Not Available'
    df = df[df['Commencement quarter'] != 'Not Available']

    # Extract year from the 'Commencement quarter'
    def find_year(x):
        try:
            return int(x.split("-")[1])
        except:
            return None

    df['Commencement Year'] = df['Commencement quarter'].apply(find_year)

    # Extract quarter and year together from 'Commencement quarter'
    def find_quarter(x):
        try:
            return x.split("-")[0]  # Extract quarter part (e.g., 'Q1')
        except:
            return None

    df['Commencement Quarter'] = df['Commencement quarter'].apply(find_quarter)

    # Combine quarter and year for consistent quarter-year format
    df['Quarter'] = df['Commencement Quarter'] + '-' + df['Commencement Year'].astype(str)

    # Find the oldest year per project and index
    oldest_year_df = df.groupby(['Index', 'rera_project'])['Commencement Year'].min().reset_index(name='Commencement Year(project wise)')

    # Merge back the oldest year data
    df = df.merge(oldest_year_df, on=['Index', 'rera_project'], how='outer')

    # Calculate building count from the 'tower_completion' column
    if 'tower_completion' in df.columns:
        # Calculate building count from the 'tower_completion' column
        df['Building Count'] = df['tower_completion'].apply(lambda x: len(eval(x).keys()))
    else:
        print("Column 'tower_completion' is missing from the DataFrame. Please check your data source or preprocessing steps.")
        # Optionally: Add a placeholder column if required
        df['Building Count'] = 0






    # Group data by rera_location and Quarter
    df1 = (
        df.groupby(['city', 'city_id', 'loc_id', 'rera_location', 'Quarter'])['Total Block Count']
        .sum()
        .reset_index(name="Total No. of Blocks (based of projects)")
    )

    # Merge with combined_counts
    combined_counts = pd.merge(
        combined_counts, 
        df1, 
        on=['city', 'city_id', 'loc_id', 'rera_location', 'Quarter'], 
        how='left'
    )

    # Fill NaN values with 0 and convert to integer
    combined_counts['Total No. of Blocks (based of projects)'] = (combined_counts['Total No. of Blocks (based of projects)'].fillna(0).astype(int))

    # Display the final DataFrame
    # combined_counts
    df['Commencement Quarter'] = pd.to_datetime(df['Commencement date (As Per RERA) for RERA Entry'], errors='coerce').dt.quarter
    df['Commencement Year'] = pd.to_datetime(df['Commencement date (As Per RERA) for RERA Entry'], errors='coerce').dt.year

    # Create a Quarter column in the format "Qx-Year"
    df['Quarter'] = df.apply(lambda x: f"Q{x['Commencement Quarter']}-{x['Commencement Year']}", axis=1)

    # Continue with the rest of the code
    #df = df[['Index', 'rera_project', 'Modified rera_location', 'Quarter', 'project_type']].drop_duplicates()

    # Grouping and counting project_types
    property_type_counts = (
        df.groupby(['city', 'city_id', 'loc_id', 'rera_location', 'Quarter', 'project_type'])
        .size()
        .unstack(fill_value=0)
        .reset_index()
    )

    # Rename columns to more descriptive names
    property_type_counts = property_type_counts.rename(columns={
        'Residential': 'No. of Residential Projects',
        'Commercial': 'No. of Commercial Projects',
        'Residential+Commercial': 'No. of Resi+Comm Projects',
        'Others': 'No. of Other Projects',
        'Industrial': 'No. of Industrial Projects'
    })#.astype(int)

    # Merge the calculated property type counts with the combined_counts DataFrame
    combined_counts = pd.merge(combined_counts, property_type_counts, on=['city', 'city_id', 'loc_id', 'rera_location', 'Quarter'], how='outer').fillna(0)#.astype(int)
    # Identify numeric columns to convert to integers
    numeric_columns = property_type_counts.columns.difference(['city', 'city_id', 'loc_id', 'rera_location', 'Quarter'])
    numeric_columns = [col for col in numeric_columns if col in combined_counts.columns]

    # Apply .astype(int) only to numeric columns
    combined_counts[numeric_columns] = combined_counts[numeric_columns].astype(int)
    print(combined_counts.columns.tolist())


    combined_counts['Total Units']=combined_counts['Flat Total']+combined_counts['Shop Total']+combined_counts['Office Total']+combined_counts['Others Total']
    combined_counts['Total Sold']=combined_counts['Flat Sold - RERA']+combined_counts['Shop Sold - RERA']+combined_counts['Office Sold - RERA']+combined_counts['Others Sold - RERA']
    combined_counts['Total Unsold']=combined_counts['Total Units']-combined_counts['Total Sold']
    # print(combined_counts.columns.tolist())




    required_columns = ['city', 'city_id', 'loc_id', 'rera_location', 'Quarter', 'Total project Commenced',
       'Completion Count by project', 'Average Floor Count',  'Phases wise Commenced Count',
       'Phases wise Completion Count',
       'Total No. of Blocks (based of projects)',
       'No. of Commercial Projects', 'Other',
       'No. of Residential Projects', 'Residential + Commercial',#'No. of Indusrial projects',
                                 'Total Units','Total Sold', 'Total Unsold','Total Carpet area supplied (sqmtr)', 'Total Carpet area consumed (sqmtr) - RERA','Total FSI (sqmtr)', 'Plot Area (sqmtr)',
       'Flat Total', 'Flat Sold - RERA','Flat Total Unsold', 'Shop Total','Shop Total Unsold',
       'Shop Sold - RERA', 'Office Total', 'Office Sold - RERA','Office Total Unsold',
       'Others Total', 'Others Sold - RERA','Others Total Unsold','1BHK Total', '1BHK Sold - RERA','1BHK Total Unsold','1.5BHK Total',
       '1.5BHK Sold - RERA','1.5BHK Total Unsold', '2BHK Total',
       '2BHK Sold - RERA','2BHK Total Unsold',
                                  '2.25BHK Total', '2.25BHK Sold - RERA','2.25BHK Total Unsold',
                                 '2.5BHK Total', '2.5BHK Sold - RERA','2.5BHK Total Unsold',
                                 '2.75BHK Total','2.75BHK Sold - RERA','2.75BHK Total Unsold',
                                 '3BHK Total', '3BHK Sold - RERA','3BHK Total Unsold',
       '>3BHK Total', '>3BHK Sold - RERA','>3BHK Total Unsold',
                                 '<1BHK Total', '<1BHK Sold - RERA','<1BHK Total Unsold', 
       'UNDEFINED FLATS Total', 'UNDEFINED FLATS Sold - RERA','UNDEFINED FLATS Total Unsold',
       #'SHOP Total','SHOP Sold - RERA','SHOP Total Unsold','OFFICE Total', 'OFFICE Sold - RERA','OFFICE Total Unsold','OTHERS Total', 'OTHERS Sold - RERA', 'OTHERS Total Unsold',
        '1.5BHK_Carpet_area_consumed_RERA', '1BHK_Carpet_area_consumed_RERA', '<1BHK_Carpet_area_consumed_RERA', 
                                 '2.25BHK_Carpet_area_consumed_RERA', 
                                 '2.5BHK_Carpet_area_consumed_RERA', '2.75BHK_Carpet_area_consumed_RERA', 
                                 '2BHK_Carpet_area_consumed_RERA', 
                 '>3BHK_Carpet_area_consumed_RERA', '3BHK_Carpet_area_consumed_RERA',
                                 'UNDEFINED FLATS_Carpet_area_consumed_RERA', #'OTHERS_Carpet_area_consumed_RERA','OFFICE_Carpet_area_consumed_RERA', 'SHOP_Carpet_area_consumed_RERA',
                  '1.5BHK_Carpet_area_supplied_RERA', 
                 '1BHK_Carpet_area_supplied_RERA', '<1BHK_Carpet_area_supplied_RERA', '2.25BHK_Carpet_area_supplied_RERA', '2.75BHK_Carpet_area_supplied_RERA',
                 '2.5BHK_Carpet_area_supplied_RERA',  '2BHK_Carpet_area_supplied_RERA',
                 '>3BHK_Carpet_area_supplied_RERA', '3BHK_Carpet_area_supplied_RERA', #
                                 'UNDEFINED FLATS_Carpet_area_supplied_RERA', #'OTHERS_Carpet_area_supplied_RERA',  'OFFICE_Carpet_area_supplied_RERA','SHOP_Carpet_area_supplied_RERA', 
                                  'Office_Carpet_area_consumed_RERA', 
                 'Others_Carpet_area_consumed_RERA', 'Shop_Carpet_area_consumed_RERA', 'Flat_Carpet_area_consumed_RERA', 
                 'Office_Carpet_area_supplied_RERA', 'Others_Carpet_area_supplied_RERA', 'Shop_Carpet_area_supplied_RERA', 
                 'Flat_Carpet_area_supplied_RERA'         ]
        # Add missing columns
    for col in required_columns:
        if col not in combined_counts.columns:
            combined_counts[col] = 0

    # Select in proper order
    combined_counts = combined_counts[required_columns]



    combined_counts=combined_counts[['city', 'city_id', 'loc_id', 'rera_location', 'Quarter', 'Total project Commenced',  'Completion Count by project', 
    'Average Floor Count','Phases wise Commenced Count',
       'Phases wise Completion Count','Total No. of Blocks (based of projects)','No. of Residential Projects','No. of Commercial Projects',#'No. of Industrial Projects',
        'Residential + Commercial','Other',#,'No. of Resi+Comm Projects',
                                 'Total Units', 'Total Sold','Total Unsold','Flat Total',
       'Flat Sold - RERA','Flat Total Unsold','Shop Total', 'Shop Sold - RERA','Shop Total Unsold', 'Office Total', 'Office Sold - RERA','Office Total Unsold',
       'Others Total', 'Others Sold - RERA','Others Total Unsold','1BHK Total', '1BHK Sold - RERA','1BHK Total Unsold','1.5BHK Total', '1.5BHK Sold - RERA','1.5BHK Total Unsold',  '2BHK Total',
       '2BHK Sold - RERA','2BHK Total Unsold','2.25BHK Total', '2.25BHK Sold - RERA','2.25BHK Total Unsold',
       '2.5BHK Total', '2.5BHK Sold - RERA','2.5BHK Total Unsold', '2.75BHK Total','2.75BHK Sold - RERA','2.75BHK Total Unsold',
                                 '3BHK Total', '3BHK Sold - RERA','3BHK Total Unsold', '>3BHK Total', '>3BHK Sold - RERA',  '>3BHK Total Unsold',#'4BHK Total', '4BHK Sold - RERA',
       #'4BHK Total Unsold','4.5BHK Total',
       #'4.5BHK Sold - RERA',  '4.5BHK Total Unsold','5BHK Total', '5BHK Sold - RERA','5BHK Total Unsold', '5.5BHK Total', '5.5BHK Sold - RERA','5.5BHK Total Unsold',
       #'6BHK Total', '6BHK Sold - RERA','6BHK Total Unsold', '8BHK Total', '8BHK Sold - RERA','8BHK Total Unsold', '9BHK Total', '9BHK Sold - RERA','9BHK Total Unsold', '12BHK Total', '12BHK Sold - RERA', '12BHK Total Unsold', 
        '<1BHK Total','<1BHK Sold - RERA','<1BHK Total Unsold','Total FSI (sqmtr)', 'Plot Area (sqmtr)', 'Total Carpet area supplied (sqmtr)',
       'Total Carpet area consumed (sqmtr) - RERA',  'UNDEFINED FLATS Total', 'UNDEFINED FLATS Sold - RERA', 'UNDEFINED FLATS Total Unsold',
                                 #'SHOP Total', 'SHOP Sold - RERA',  'SHOP Total Unsold','OFFICE Total', 'OFFICE Sold - RERA','OFFICE Total Unsold','OTHERS Total',
       #'OTHERS Sold - RERA','OTHERS Total Unsold',
       '1.5BHK_Carpet_area_consumed_RERA', '1BHK_Carpet_area_consumed_RERA', '<1BHK_Carpet_area_consumed_RERA', '2.25BHK_Carpet_area_consumed_RERA', 
                 '2.5BHK_Carpet_area_consumed_RERA', '2.75BHK_Carpet_area_consumed_RERA', 
                                 '2BHK_Carpet_area_consumed_RERA', 
                 '>3BHK_Carpet_area_consumed_RERA', '3BHK_Carpet_area_consumed_RERA',# '3.75BHK_Carpet_area_consumed_RERA', 
                 #'4.5BHK_Carpet_area_consumed_RERA', '4BHK_Carpet_area_consumed_RERA', '5.5BHK_Carpet_area_consumed_RERA', 
                 #'5BHK_Carpet_area_consumed_RERA', '6BHK_Carpet_area_consumed_RERA', '7BHK_Carpet_area_consumed_RERA',
                 #'8BHK_Carpet_area_consumed_RERA','9BHK_Carpet_area_consumed_RERA', '12BHK_Carpet_area_consumed_RERA', 
                                 'UNDEFINED FLATS_Carpet_area_consumed_RERA', #'OTHERS_Carpet_area_consumed_RERA','OFFICE_Carpet_area_consumed_RERA', 'SHOP_Carpet_area_consumed_RERA',
                  '1.5BHK_Carpet_area_supplied_RERA', 
                 '1BHK_Carpet_area_supplied_RERA', '<1BHK_Carpet_area_supplied_RERA', '2.25BHK_Carpet_area_supplied_RERA', 
                 '2.5BHK_Carpet_area_supplied_RERA', '2.75BHK_Carpet_area_supplied_RERA',
                                 '2BHK_Carpet_area_supplied_RERA',
                 '>3BHK_Carpet_area_supplied_RERA', '3BHK_Carpet_area_supplied_RERA', #'3.75BHK_Carpet_area_supplied_RERA', 
                 #'4.5BHK_Carpet_area_supplied_RERA', '4BHK_Carpet_area_supplied_RERA', '5.5BHK_Carpet_area_supplied_RERA', 
                 #'5BHK_Carpet_area_supplied_RERA', '6BHK_Carpet_area_supplied_RERA', '7BHK_Carpet_area_supplied_RERA',
                 #'8BHK_Carpet_area_supplied_RERA','9BHK_Carpet_area_supplied_RERA', '12BHK_Carpet_area_supplied_RERA',
                                 'UNDEFINED FLATS_Carpet_area_supplied_RERA',# 'OTHERS_Carpet_area_supplied_RERA','OFFICE_Carpet_area_supplied_RERA', 'SHOP_Carpet_area_supplied_RERA',
                                 'Office_Carpet_area_consumed_RERA', 
                 'Others_Carpet_area_consumed_RERA', 'Shop_Carpet_area_consumed_RERA', 'Flat_Carpet_area_consumed_RERA', 
                 'Office_Carpet_area_supplied_RERA', 'Others_Carpet_area_supplied_RERA', 'Shop_Carpet_area_supplied_RERA', 
                 'Flat_Carpet_area_supplied_RERA'
        ]]
    
    combined_counts=combined_counts.rename(columns={'Total FSI':'Total FSI (sqmtr)','Plot Area':'Plot Area (sqmtr)','Phases wise Commenced Count':'rera entry wise Commenced Count',
       'Phases wise Completion Count':'rera entry wise Completion Count','Other':'No. of Other Projects'})
    return combined_counts
final_df4=qoq(df)
if 'city' in df.columns and 'rera_location' in final_df4.columns and 'city' not in final_df4.columns:
    location_city_map = df.drop_duplicates('rera_location').set_index('rera_location')['city']
    final_df4.insert(list(final_df4.columns).index('rera_location') + 1, 'city', final_df4['rera_location'].map(location_city_map))
elif 'city' in final_df4.columns and 'rera_location' in final_df4.columns:
    cols = list(final_df4.columns)
    cols.remove('city')
    cols.insert(cols.index('rera_location') + 1, 'city')
    final_df4 = final_df4[cols]
final_df4.to_excel(out("QoQ_Location_wise.xlsx"), index=False)
# print('qoq_loc',qoq_loc.columns)
print('final_df4',final_df4.columns)



print('Finished processing qoq.py')

# =========================================
# --- FROM total_location.py ---
# =========================================

import pandas as pd

df=pd.read_excel(out("Total - Project cum RERA Entry.xlsx"))
combined_counts= pd.read_excel(out("YoY_Location_wise.xlsx"))
def loc(combined_counts,df):
    # Ensure IDs are present by merging with a mapping if they were lost during earlier Excel saves
    if 'city_id' not in combined_counts.columns or 'loc_id' not in combined_counts.columns:
        with engine.connect() as conn:
            loc_map = pd.read_sql(text("SELECT loc_id, city_id, loc_name as rera_location FROM location"), con=conn)
            # Standardize for merging
            loc_map['rera_location'] = loc_map['rera_location'].str.strip().str.upper()
            combined_counts['rera_location_tmp'] = combined_counts['rera_location'].str.strip().str.upper()
            
            # Remove existing ID columns from combined_counts to avoid conflicts
            combined_counts = combined_counts.drop(columns=[c for c in ['city_id', 'loc_id'] if c in combined_counts.columns])
            
            combined_counts = combined_counts.merge(loc_map, left_on='rera_location_tmp', right_on='rera_location', how='left').drop(columns=['rera_location_tmp', 'rera_location_y']).rename(columns={'rera_location_x': 'rera_location'})
    
    agg_columns = ['Total projects Commenced','Completion Count by project',   
                'rera entry wise commencement count',
        'Total No. of Blocks (based of projects)',
        'No. of Commercial Projects', 'No. of others projects',
        'No. of Residential Projects', 'Residential + Commercial',#'No. of Indusrial projects',
                'Total Units','Total Sold', 'Total Unsold','Total Carpet area supplied (sqmtr)', 'Total Carpet area consumed (sqmtr) - RERA','Total FSI (sqmtr)', 'Plot Area (sqmtr)',
        'Flat Total', 'Flat Sold - RERA','Flat Total Unsold', 'Shop Total','Shop Total Unsold',
        'Shop Sold - RERA', 'Office Total', 'Office Sold - RERA','Office Total Unsold',
        'Others Total', 'Others Sold - RERA','Others Total Unsold','1BHK Total', '1BHK Sold - RERA','1BHK Total Unsold','1.5BHK Total',
        '1.5BHK Sold - RERA','1.5BHK Total Unsold', '2BHK Total','<1BHK Total', '<1BHK Sold - RERA','<1BHK Total Unsold',
        '2BHK Sold - RERA','2BHK Total Unsold',
                 '2.25BHK Total', '2.25BHK Sold - RERA','2.25BHK Total Unsold',
                '2.5BHK Total', '2.5BHK Sold - RERA','2.5BHK Total Unsold',
                 '2.75BHK Total','2.75BHK Sold - RERA','2.75BHK Total Unsold',
                '3BHK Total', '3BHK Sold - RERA','3BHK Total Unsold',
        
        'UNDEFINED FLATS Total', 'UNDEFINED FLATS Sold - RERA','UNDEFINED FLATS Total Unsold',#,'SHOP Total',
       # 'SHOP Sold - RERA','SHOP Total Unsold','OFFICE Total', 'OFFICE Sold - RERA','OFFICE Total Unsold','OTHERS Total', 'OTHERS Sold - RERA', 'OTHERS Total Unsold',
                '1.5BHK_Carpet_area_consumed_RERA', '1BHK_Carpet_area_consumed_RERA', '<1BHK_Carpet_area_consumed_RERA', '2.25BHK_Carpet_area_consumed_RERA', 
                    '2.5BHK_Carpet_area_consumed_RERA',
                 '2.75BHK_Carpet_area_consumed_RERA', 
                '2BHK_Carpet_area_consumed_RERA', 
                    '>3BHK_Carpet_area_consumed_RERA', '3BHK_Carpet_area_consumed_RERA',
                'UNDEFINED FLATS_Carpet_area_consumed_RERA',# 'OTHERS_Carpet_area_consumed_RERA','OFFICE_Carpet_area_consumed_RERA', 'SHOP_Carpet_area_consumed_RERA', 
                '1.5BHK_Carpet_area_supplied_RERA', 
                    '1BHK_Carpet_area_supplied_RERA', '<1BHK_Carpet_area_supplied_RERA','2.25BHK_Carpet_area_supplied_RERA', '2.75BHK_Carpet_area_supplied_RERA', 
                    '2.5BHK_Carpet_area_supplied_RERA', 
                '2BHK_Carpet_area_supplied_RERA',
                    '>3BHK_Carpet_area_supplied_RERA', '3BHK_Carpet_area_supplied_RERA',
                'UNDEFINED FLATS_Carpet_area_supplied_RERA', #'OTHERS_Carpet_area_supplied_RERA', 'OFFICE_Carpet_area_supplied_RERA', 'SHOP_Carpet_area_supplied_RERA', 
                'Office_Carpet_area_consumed_RERA', 
                    'Others_Carpet_area_consumed_RERA', 'Shop_Carpet_area_consumed_RERA', 'Flat_Carpet_area_consumed_RERA', 
                    'Office_Carpet_area_supplied_RERA', 'Others_Carpet_area_supplied_RERA', 'Shop_Carpet_area_supplied_RERA', 
                    'Flat_Carpet_area_supplied_RERA' ]
#combined_counts_grouped = combined_counts.groupby('rera_location').agg({**{col: 'sum' for col in agg_columns},'Average Floor Count':'mean'}).astype(int).reset_index()
    def mean_excluding_zeros(series):
        filtered = series[series > 0]  # Exclude zero values
        return filtered.mean() if len(filtered) > 0 else 0

    # Apply groupby with custom aggregation
    available_agg_cols = {col: 'sum' for col in agg_columns if col in combined_counts.columns}
    
    combined_counts_grouped = combined_counts.groupby('rera_location').agg(
        {
            **available_agg_cols,
            'city': 'first',
            'city_id': 'first',
            'loc_id': 'first',
            'Average Floor Count': lambda x: mean_excluding_zeros(x)
        }
    ).reset_index()

    # Drop non-numeric for astype(int) if necessary, or just convert what we can
    int_cols = [col for col in combined_counts_grouped.columns if col not in ['rera_location', 'city']]
    combined_counts_grouped[int_cols] = combined_counts_grouped[int_cols].fillna(0).astype(int)

# # Convert integer columns to integers (if required)
# for col in combined_counts_grouped.columns:
#     if col not in ['rera_location']:
#         combined_counts_grouped[col] = combined_counts_grouped[col].astype(int)
    combined_counts_grouped 
    from datetime import datetime
    print(df.columns.tolist())

    # Get the current date
    current_date = datetime.now()
    print(f"Current date: {current_date}")

    # Convert 'Year' to a datetime object for comparison (assuming 'Month' and 'Day' are columns)
    # Example: combined_counts['Date'] = pd.to_datetime(combined_counts[['Year', 'Month', 'Day']])
    df['Completion Date'] = pd.to_datetime(df['Final Completion date of the Project'], format='%d/%m/%Y')  # Adjust if Month/Day exists

    # Count under-construction projects (completion dates in the future)
    uc_projects = df[df['Completion Date'] > current_date] \
        .groupby('rera_location')['Index'].nunique()

    # Count completed projects (completion dates on or before the current date)
    completed_projects = df[df['Completion Date'] <= current_date] \
        .groupby('rera_location')['Index'].nunique()

    # Display the results
    print("Under-construction projects:")
    print(uc_projects)

    print("\nCompleted projects:")
    print(completed_projects)

    # Map the calculated values to `combined_counts_grouped` using the `rera_location` column
    combined_counts_grouped['U/C Projects'] = combined_counts_grouped['rera_location'].map(uc_projects).fillna(0).astype(int)
    combined_counts_grouped['Completed Projects'] = combined_counts_grouped['rera_location'].map(completed_projects).fillna(0).astype(int)

    print("\nCombined Counts Grouped:")
    print(combined_counts_grouped)
    df['Completion Date'] = pd.to_datetime(df['Completion date(As Per RERA) for RERA Entry'], format='%d/%m/%Y')  # Adjust if Month/Day exists

    # Count under-construction projects (completion dates in the future)
    uc_projects = df[df['Completion Date'] > current_date] \
        .groupby('rera_location')['Index'].count()

    # Count completed projects (completion dates on or before the current date)
    completed_projects = df[df['Completion Date'] <= current_date] \
        .groupby('rera_location')['Index'].count()

    # Display the results
    print("Under-construction projects:")
    print(uc_projects)

    print("\nCompleted projects:")
    print(completed_projects)

    # Map the calculated values to `combined_counts_grouped` using the `rera_location` column
    combined_counts_grouped['U/C Rera Entries'] = combined_counts_grouped['rera_location'].map(uc_projects).fillna(0).astype(int)
    combined_counts_grouped['Completed Rera Entries'] = combined_counts_grouped['rera_location'].map(completed_projects).fillna(0).astype(int)

    print("\nCombined Counts Grouped:")
    print(combined_counts_grouped)
    combined_counts_grouped=combined_counts_grouped.rename(columns={'Commencement Count by project':'Total projects Commencemened','Phases wise Commencement Count': 'Total no.of rera entry','rera entry wise commencement count':'total no.of rera entry'})
# Calculate the total number of unique developers for each location
    unique_developers = df.groupby('rera_location')['organization_individual'].nunique()

    # Assign the result to the appropriate column in combined_counts_grouped
    combined_counts_grouped['Total no. of Unique developers'] = combined_counts_grouped['rera_location'].map(unique_developers).fillna(0).astype(int)

    # city and city_id are already in combined_counts_grouped from the .agg() call
    # combined_counts_grouped.insert(0, 'city', city_series)
    # combined_counts_grouped.insert(1, 'city_id', city_id_series)

    return combined_counts_grouped
final_df3= loc(combined_counts,df)
# excel_file_path = r'C:\Users\user\Downloads\Mumbai_Total - Location wise.xlsx'#rera_summery(sheet 1).xlsx'
if 'city' in final_df3.columns:
    cols = list(final_df3.columns)
    cols.remove('city')
    if 'city_id' in cols: cols.remove('city_id')
    rera_loc_idx = cols.index('rera_location')
    cols.insert(rera_loc_idx + 1, 'city')
    if 'city_id' in final_df3.columns:
        cols.insert(rera_loc_idx + 2, 'city_id')
    final_df3 = final_df3[cols]
final_df3.to_excel(out('Total_Location_wise.xlsx'),index=False)
print('Finished processing total_location.py')


# =========================================
# --- FROM city_adb2 (1).ipynb ---
# =========================================

def generate_city_overviews(total_loc, yoy_loc, qoq_loc, raw_df):
    import pandas as pd
    import numpy as np
    
    city_name = raw_df['city'].iloc[0] if 'city' in raw_df.columns else 'Unknown'
    
    # helper for ensuring city exists
    for df_ in [total_loc, yoy_loc, qoq_loc]:
        if 'city' not in df_.columns:
            df_['city'] = city_name

    # 1. City Overview (from Total Location)
    city_cols = ['Total projects Commenced', 'Completion Count by project', 'total no.of rera entry', 'Total No. of Blocks (based of projects)', 'No. of Commercial Projects', 
    'No. of others projects', 'No. of Residential Projects', 'Residential + Commercial', 'Total Units', 'Total Sold', 'Total Unsold', 
    'Total Carpet area supplied (sqmtr)', 'Total Carpet area consumed (sqmtr) - RERA', 'Total FSI (sqmtr)', 'Plot Area (sqmtr)', 'Flat Total', 'Flat Sold - RERA', 
    'Flat Total Unsold', 'Shop Total', 'Shop Total Unsold', 'Shop Sold - RERA', 'Office Total', 'Office Sold - RERA', 'Office Total Unsold', 'Others Total', 
    'Others Sold - RERA', 'Others Total Unsold', '1BHK Total', '1BHK Sold - RERA', '1BHK Total Unsold', '1.5BHK Total', '1.5BHK Sold - RERA', '1.5BHK Total Unsold',
     '2BHK Total', '<1BHK Total', '<1BHK Sold - RERA', '<1BHK Total Unsold', '2BHK Sold - RERA', '2BHK Total Unsold', '2.25BHK Total', '2.25BHK Sold - RERA', 
     '2.25BHK Total Unsold', '2.5BHK Total', '2.5BHK Sold - RERA', '2.5BHK Total Unsold', '2.75BHK Total', '2.75BHK Sold - RERA', '2.75BHK Total Unsold', 
     '3BHK Total', '3BHK Sold - RERA', '3BHK Total Unsold', 'UNDEFINED FLATS Total', 'UNDEFINED FLATS Sold - RERA', 'UNDEFINED FLATS Total Unsold', 
    # 'SHOP Total', 'SHOP Sold - RERA', 'SHOP Total Unsold', 'OFFICE Total', 'OFFICE Sold - RERA', 'OFFICE Total Unsold', 'OTHERS Total', 'OTHERS Sold - RERA', 'OTHERS Total Unsold',
      '1.5BHK_Carpet_area_consumed_RERA', '1BHK_Carpet_area_consumed_RERA', '<1BHK_Carpet_area_consumed_RERA', 
     '2.25BHK_Carpet_area_consumed_RERA', '2.5BHK_Carpet_area_consumed_RERA', '2.75BHK_Carpet_area_consumed_RERA', '2BHK_Carpet_area_consumed_RERA', 
     '>3BHK_Carpet_area_consumed_RERA', '3BHK_Carpet_area_consumed_RERA', 'UNDEFINED FLATS_Carpet_area_consumed_RERA', '1.5BHK_Carpet_area_supplied_RERA',
      '1BHK_Carpet_area_supplied_RERA', '<1BHK_Carpet_area_supplied_RERA', '2.25BHK_Carpet_area_supplied_RERA', '2.75BHK_Carpet_area_supplied_RERA', 
      '2.5BHK_Carpet_area_supplied_RERA', '2BHK_Carpet_area_supplied_RERA', '>3BHK_Carpet_area_supplied_RERA', '3BHK_Carpet_area_supplied_RERA', 
      'UNDEFINED FLATS_Carpet_area_supplied_RERA', 'Office_Carpet_area_consumed_RERA', 'Others_Carpet_area_consumed_RERA', 'Shop_Carpet_area_consumed_RERA', 
      'Flat_Carpet_area_consumed_RERA', 'Office_Carpet_area_supplied_RERA', 'Others_Carpet_area_supplied_RERA', 'Shop_Carpet_area_supplied_RERA', 
      'Flat_Carpet_area_supplied_RERA', 'Average Floor Count', 'U/C Projects', 'Completed Projects', 'U/C Rera Entries', 'Completed Rera Entries', 
      'Total no. of Unique developers']
    city_agg = {col: 'sum' for col in city_cols if col in total_loc.columns}
    city_df = total_loc.groupby(['city_id']).agg(city_agg).reset_index()
    
    # shares
    city_df['residential share (in %)'] = None
    city_df['commercial share (in %)'] = None
    city_df['others share (in %)'] = None
    city_df['residential+ commercial share (in %)'] = None
    
    denom_cols = []
    for c in ['No. of Residential Projects', 'Residential + Commercial', 'No. of Commercial Projects', 'No. of others projects']:
        if c in city_df.columns:
            denom_cols.append(c)
    
    if denom_cols:
        city_df['denominator'] = city_df[denom_cols].sum(axis=1)
        if 'No. of Residential Projects' in city_df.columns:
            city_df['residential share (in %)'] = ((city_df['No. of Residential Projects'])*100 / city_df['denominator']).round(2)
        if 'Residential + Commercial' in city_df.columns:
            city_df['residential+ commercial share (in %)'] = ((city_df['Residential + Commercial'])*100 / city_df['denominator']).round(2)
        if 'No. of Commercial Projects' in city_df.columns:
            city_df['commercial share (in %)'] = ((city_df['No. of Commercial Projects'])*100 / city_df['denominator']).round(2)
        if 'No. of others projects' in city_df.columns:
            city_df['others share (in %)'] = ((city_df['No. of others projects'])*100 / city_df['denominator']).round(2)
            
    # 2. YoY Overview
    yoy_cols = ['Total projects Commenced', 'Completion Count by project', 'Average Floor Count', 'rera entry wise commencement count', 'rera entry wise completion count',
     'Total No. of Blocks (based of projects)', 'No. of Commercial Projects', 'No. of others projects', 'No. of Residential Projects', 'Residential + Commercial',
      'Total Units', 'Total Sold', 'Total Unsold', 'Total Carpet area supplied (sqmtr)', 'Total Carpet area consumed (sqmtr) - RERA', 'Total FSI (sqmtr)', 
      'Plot Area (sqmtr)', 'Flat Total', 'Flat Sold - RERA', 'Flat Total Unsold', 'Shop Total', 'Shop Total Unsold', 'Shop Sold - RERA', 'Office Total',
       'Office Sold - RERA', 'Office Total Unsold', 'Others Total', 'Others Sold - RERA', 'Others Total Unsold', '1BHK Total', '1BHK Sold - RERA', 
       '1BHK Total Unsold', '1.5BHK Total', '1.5BHK Sold - RERA', '1.5BHK Total Unsold', '2BHK Total', '2BHK Sold - RERA', '2BHK Total Unsold', '2.25BHK Total',
        '2.25BHK Sold - RERA', '2.25BHK Total Unsold', '2.5BHK Total', '2.5BHK Sold - RERA', '2.5BHK Total Unsold', '2.75BHK Total', '2.75BHK Sold - RERA',
         '2.75BHK Total Unsold', '3BHK Total', '3BHK Sold - RERA', '3BHK Total Unsold', '>3BHK Total', '>3BHK Sold - RERA', '>3BHK Total Unsold', '<1BHK Total', 
         '<1BHK Sold - RERA', '<1BHK Total Unsold', 'UNDEFINED FLATS Total', 'UNDEFINED FLATS Sold - RERA', 'UNDEFINED FLATS Total Unsold', #'SHOP Total', 
         #'SHOP Sold - RERA', 'SHOP Total Unsold', 'OFFICE Total', 'OFFICE Sold - RERA', 'OFFICE Total Unsold', 'OTHERS Total', 'OTHERS Sold - RERA', 'OTHERS Total Unsold',
          '1.5BHK_Carpet_area_consumed_RERA', '1BHK_Carpet_area_consumed_RERA', '<1BHK_Carpet_area_consumed_RERA', 
         '2.25BHK_Carpet_area_consumed_RERA', '2.5BHK_Carpet_area_consumed_RERA', '2.75BHK_Carpet_area_consumed_RERA', '2BHK_Carpet_area_consumed_RERA',
          '>3BHK_Carpet_area_consumed_RERA', '3BHK_Carpet_area_consumed_RERA', 'UNDEFINED FLATS_Carpet_area_consumed_RERA', '1.5BHK_Carpet_area_supplied_RERA',
           '1BHK_Carpet_area_supplied_RERA', '<1BHK_Carpet_area_supplied_RERA', '2.25BHK_Carpet_area_supplied_RERA', '2.75BHK_Carpet_area_supplied_RERA', 
           '2.5BHK_Carpet_area_supplied_RERA', '2BHK_Carpet_area_supplied_RERA', '>3BHK_Carpet_area_supplied_RERA', '3BHK_Carpet_area_supplied_RERA',
            'UNDEFINED FLATS_Carpet_area_supplied_RERA', 'Office_Carpet_area_consumed_RERA', 'Others_Carpet_area_consumed_RERA', 'Shop_Carpet_area_consumed_RERA',
             'Flat_Carpet_area_consumed_RERA', 'Office_Carpet_area_supplied_RERA', 'Others_Carpet_area_supplied_RERA', 'Shop_Carpet_area_supplied_RERA', 
             'Flat_Carpet_area_supplied_RERA']
    yoy_agg = {col: 'sum' for col in yoy_cols if col in yoy_loc.columns}
    yoy_df = pd.DataFrame()
    if 'Year' in yoy_loc.columns:
        yoy_df = yoy_loc.groupby(['city_id', 'Year']).agg(yoy_agg).reset_index()

    # 3. QoQ Overview
    qoq_cols = ['Total project Commenced', 'Completion Count by project', 'Average Floor Count', 'rera entry wise Commenced Count', 'rera entry wise Completion Count',
     'Total No. of Blocks (based of projects)', 'No. of Residential Projects', 'No. of Commercial Projects', 'Residential + Commercial', 'No. of Other Projects', 
     'Total Units', 'Total Sold', 'Total Unsold', 'Flat Total', 'Flat Sold - RERA', 'Flat Total Unsold', 'Shop Total', 'Shop Sold - RERA', 'Shop Total Unsold',
      'Office Total', 'Office Sold - RERA', 'Office Total Unsold', 'Others Total', 'Others Sold - RERA', 'Others Total Unsold', '1BHK Total', '1BHK Sold - RERA', 
      '1BHK Total Unsold', '1.5BHK Total', '1.5BHK Sold - RERA', '1.5BHK Total Unsold', '2BHK Total', '2BHK Sold - RERA', '2BHK Total Unsold', '2.25BHK Total', 
      '2.25BHK Sold - RERA', '2.25BHK Total Unsold', '2.5BHK Total', '2.5BHK Sold - RERA', '2.5BHK Total Unsold', '2.75BHK Total', '2.75BHK Sold - RERA', 
      '2.75BHK Total Unsold', '3BHK Total', '3BHK Sold - RERA', '3BHK Total Unsold', '>3BHK Total', '>3BHK Sold - RERA', '>3BHK Total Unsold', '<1BHK Total', 
      '<1BHK Sold - RERA', '<1BHK Total Unsold', 'Total FSI (sqmtr)', 'Plot Area (sqmtr)', 'Total Carpet area supplied (sqmtr)', 'Total Carpet area consumed (sqmtr) - RERA',
       'UNDEFINED FLATS Total', 'UNDEFINED FLATS Sold - RERA', 'UNDEFINED FLATS Total Unsold', #'SHOP Total', 'SHOP Sold - RERA', 'SHOP Total Unsold', 'OFFICE Total',
        #'OFFICE Sold - RERA', 'OFFICE Total Unsold', 'OTHERS Total', 'OTHERS Sold - RERA', 'OTHERS Total Unsold', 
        '1.5BHK_Carpet_area_consumed_RERA', '1BHK_Carpet_area_consumed_RERA', '<1BHK_Carpet_area_consumed_RERA', '2.25BHK_Carpet_area_consumed_RERA', '2.5BHK_Carpet_area_consumed_RERA', 
        '2.75BHK_Carpet_area_consumed_RERA', '2BHK_Carpet_area_consumed_RERA', '>3BHK_Carpet_area_consumed_RERA', '3BHK_Carpet_area_consumed_RERA', 
        'UNDEFINED FLATS_Carpet_area_consumed_RERA', '1.5BHK_Carpet_area_supplied_RERA', '1BHK_Carpet_area_supplied_RERA', '<1BHK_Carpet_area_supplied_RERA', 
        '2.25BHK_Carpet_area_supplied_RERA', '2.5BHK_Carpet_area_supplied_RERA', '2.75BHK_Carpet_area_supplied_RERA', '2BHK_Carpet_area_supplied_RERA', 
        '>3BHK_Carpet_area_supplied_RERA', '3BHK_Carpet_area_supplied_RERA', 'UNDEFINED FLATS_Carpet_area_supplied_RERA', 'Office_Carpet_area_consumed_RERA', 
        'Others_Carpet_area_consumed_RERA', 'Shop_Carpet_area_consumed_RERA', 'Flat_Carpet_area_consumed_RERA', 'Office_Carpet_area_supplied_RERA', 
        'Others_Carpet_area_supplied_RERA', 'Shop_Carpet_area_supplied_RERA', 'Flat_Carpet_area_supplied_RERA']
    qoq_agg = {col: 'sum' for col in qoq_cols if col in qoq_loc.columns}
    qoq_df = pd.DataFrame()
    if 'Quarter' in qoq_loc.columns:
        qoq_df = qoq_loc.groupby(['city_id', 'Quarter']).agg(qoq_agg).reset_index()

    return city_df, yoy_df, qoq_df

# Generate and save City Overviews
print("Generating City Overviews...")
city_df, yoy_df, qoq_df = generate_city_overviews(final_df3, final_df2, final_df4, df)

city_overview_path = out("city_overview.xlsx")
yoy_overview_path = out("city_overview_yoy.xlsx")
qoq_overview_path = out("city_overview_qoq.xlsx")

city_df.to_excel(city_overview_path, index=False)
if not yoy_df.empty:
    yoy_df.to_excel(yoy_overview_path, index=False)
if not qoq_df.empty:
    qoq_df.to_excel(qoq_overview_path, index=False)
    
print("City overviews saved to separate files.")
print("Finished processing city adb2 logic.")







# =========================================
# --- SAVE OUTPUTS TO DATABASE ---
# =========================================
def save_to_db(df, table_name, if_exists='append'):
    if not SAVE_TO_DB_FLAG:
        print(f"⏩ Skipped (SAVE_TO_DB is false): {table_name}")
        return

    if df is None or df.empty:
        print(f"⚠️  Skipped (empty): {table_name}")
        return

    df_to_save = df.copy()

    # Convert dicts and lists to JSON strings
    for col in df_to_save.columns:
        if df_to_save[col].apply(lambda x: isinstance(x, (dict, list))).any():
            df_to_save[col] = df_to_save[col].apply(
                lambda x: json.dumps(x) if isinstance(x, (dict, list)) else x
            )

    with engine.connect() as conn:
        insp = inspect(engine)
        all_tables = insp.get_table_names()
        # Case-insensitive check to find actual table name in DB
        actual_table_name = next((t for t in all_tables if t.lower() == table_name.lower()), None)

        if SELECTED_CITIES:
            if actual_table_name:
                # Table exists → delete rows for selected cities then append
                print(f"🗑️  Replacing data for {', '.join(SELECTED_CITIES)} in {actual_table_name}...")
                
                # Check if 'city' column exists in the table before deleting
                existing_cols = [col['name'] for col in insp.get_columns(actual_table_name)]
                if 'city' in existing_cols:
                    # Create placeholders for each city
                    placeholders = ', '.join([f':city_{i}' for i in range(len(SELECTED_CITIES))])
                    # Fix: Quote table name to handle case-sensitivity issues in PostgreSQL
                    delete_query = text(f'DELETE FROM "{actual_table_name}" WHERE "city" IN ({placeholders})')
                    
                    # Create a dictionary of parameters
                    params = {f'city_{i}': city for i, city in enumerate(SELECTED_CITIES)}
                    
                    conn.execute(delete_query, params)
                    conn.commit()
                else:
                    print(f"  ⚠️  No 'city' column in {actual_table_name} — skipping delete, appending instead")

                df_to_save.to_sql(actual_table_name, con=conn, if_exists='append', index=False)
            else:
                # Table does NOT exist yet → just create it
                print(f"🆕 Table '{table_name}' not found — creating it...")
                df_to_save.to_sql(table_name, con=conn, if_exists='replace', index=False)
                conn.commit()

        else:
            # ALL cities → replace entire table
            print(f"🔄 Replacing entire table {table_name}...")
            df_to_save.to_sql(table_name, con=conn, if_exists='replace', index=False)
            conn.commit()

    print(f"✅ Saved: {table_name} ({len(df_to_save)} rows)")


def align_columns(dfs):
    """Add missing columns (filled with 0) preserving first-seen column order."""
    seen = []
    for df_ in dfs:
        for c in df_.columns:
            if c not in seen:
                seen.append(c)
    for df_ in dfs:
        for col in seen:
            if col not in df_.columns:
                df_[col] = 0
# ─────────────────────────────────────────
# 1. CITY OVERVIEW TABLE
#    city_df (Overall) + yoy_df (YoY) + qoq_df (QoQ)
# ─────────────────────────────────────────
city_overall = city_df.copy()
city_overall.insert(1, 'period', 'Overall')
city_overall['report_type'] = 'overall'
city_parts = [city_overall]
if not yoy_df.empty:
    city_yoy_save = yoy_df.copy()
    city_yoy_save['period'] = city_yoy_save['Year'].astype(str)
    city_yoy_save.drop(columns=['Year'], inplace=True)
    cols = [c for c in city_yoy_save.columns if c != 'period']
    cols.insert(1, 'period')
    city_yoy_save = city_yoy_save[cols]
    city_yoy_save['report_type'] = 'YoY'
    city_parts.append(city_yoy_save)
if not qoq_df.empty:
    city_qoq_save = qoq_df.copy()
    city_qoq_save['period'] = city_qoq_save['Quarter'].astype(str)
    city_qoq_save.drop(columns=['Quarter'], inplace=True)
    cols = [c for c in city_qoq_save.columns if c != 'period']
    cols.insert(1, 'period')
    city_qoq_save = city_qoq_save[cols]
    city_qoq_save['report_type'] = 'QoQ'
    city_parts.append(city_qoq_save)
align_columns(city_parts)
print("Columns in city_parts[0]:", city_parts[0].columns.tolist())
city_combined = pd.concat(city_parts, ignore_index=True)
print("Columns in city_combined before merge:", city_combined.columns.tolist())

# --- Add city_id, loc_id, proj_id from DB ---
def normalize_key(val):
    if val is None or pd.isna(val):
        return ""
    # Convert to string, replace newlines/tabs with space, strip, upper, and collapse spaces
    s = str(val).replace("\n", " ").replace("\t", " ")
    s = " ".join(s.split()) # Collapses multiple spaces and strips
    return s.strip().upper()

def normalize_map_df(df, columns):
    for col in columns:
        if col in df.columns:
            df[col] = df[col].apply(normalize_key)
    return df

with engine.connect() as conn:
    city_map = pd.read_sql(text("SELECT city_id, city_name as city FROM city"), con=conn)
    loc_map = pd.read_sql(text("SELECT loc_id, city_id, loc_name as rera_location FROM location"), con=conn)
    proj_map = pd.read_sql(text("SELECT proj_id, loc_id, rera_proj_name as rera_project FROM project"), con=conn)

# Normalize mapping identifiers for robust matching
city_map = normalize_map_df(city_map, ['city'])
loc_map = normalize_map_df(loc_map, ['rera_location'])
proj_map = normalize_map_df(proj_map, ['rera_project'])

def safe_merge_ids(df, map_df, join_on):
    """Merges IDs while preventing column duplication and normalizing keys."""
    df_copy = df.copy()
    map_copy = map_df.copy()
    
    # Normalize join keys in both dataframes to ensure type (all str) and content consistency
    for col in join_on:
        if col in df_copy.columns:
            df_copy[col] = df_copy[col].apply(normalize_key)
        if col in map_copy.columns:
            map_copy[col] = map_copy[col].apply(normalize_key)
            
    # Drop existing ID columns from map_df if they exist in df to avoid suffixes
    cols_to_drop = [c for c in map_copy.columns if c in df_copy.columns and c not in join_on]
    if cols_to_drop:
        df_copy = df_copy.drop(columns=cols_to_drop)
    
    return df_copy.merge(map_copy, on=join_on, how='left')


# 1. CITY OVERVIEW TABLE
print("city_combined columns:", city_combined.columns.tolist())
print("city_map columns:", city_map.columns.tolist())
city_combined = safe_merge_ids(city_combined, city_map, ['city_id'])
front = [c for c in ['city', 'city_id', 'period', 'report_type'] if c in city_combined.columns]
city_combined = city_combined[front + [c for c in city_combined.columns if c not in front]]
save_to_db(city_combined, 'ADB2_City_overview')

# 2. LOCATION OVERVIEW TABLE
loc_overall = final_df3.copy()
loc_overall.insert(1, 'period', 'Overall')
loc_overall['report_type'] = 'overall'
loc_yoy = final_df2.copy()
loc_yoy['period'] = loc_yoy['Year'].astype(str)
loc_yoy.drop(columns=['Year'], inplace=True)
cols = [c for c in loc_yoy.columns if c != 'period']
cols.insert(1, 'period')
loc_yoy = loc_yoy[cols]
loc_yoy['report_type'] = 'YoY'
loc_qoq = final_df4.copy()
loc_qoq['period'] = loc_qoq['Quarter'].astype(str)
loc_qoq.drop(columns=['Quarter'], inplace=True)
cols = [c for c in loc_qoq.columns if c != 'period']
cols.insert(1, 'period')
loc_qoq = loc_qoq[cols]
loc_qoq['report_type'] = 'QoQ'
loc_parts = [loc_overall, loc_yoy, loc_qoq]
align_columns(loc_parts)
print("Columns in loc_parts[0]:", loc_parts[0].columns.tolist())
loc_combined = pd.concat(loc_parts, ignore_index=True)
print("Columns in loc_combined:", loc_combined.columns.tolist())

# IDs are already in loc_combined from the functions, but ensure city_id is there for overall if needed
front = [c for c in ['rera_location', 'city', 'city_id', 'loc_id', 'period', 'report_type'] if c in loc_combined.columns]
loc_combined = loc_combined[front + [c for c in loc_combined.columns if c not in front]]
save_to_db(loc_combined, 'ADB2_Location_overview')

# 3. PROJECT TABLES
# IDs are now preserved from property_transaction_db2, so no need for map merges
print("Columns in final_output:", final_output.columns.tolist())
print("Columns in rera_grand:", rera_grand.columns.tolist())
front = [c for c in ['rera_project', 'proj_id', 'rera_location', 'loc_id', 'city', 'city_id'] if c in final_output.columns]
final_output = final_output[front + [c for c in final_output.columns if c not in front]]
save_to_db(final_output, 'ADB2_Project_wise_summary')

front = [c for c in ['rera_project', 'proj_id', 'rera_location', 'loc_id', 'city', 'city_id'] if c in rera_grand.columns]
rera_grand = rera_grand[front + [c for c in rera_grand.columns if c not in front]]

# ── Special handling for total_project_cum_rera_entry ──
# This table needs to be rebuilt with the full schema each time
target_table = 'ADB2_total_project_cum_rera_entry'
if SELECTED_CITIES:
    with engine.connect() as conn:
        insp = inspect(engine)
        all_tables = insp.get_table_names()
        actual_table_name = next((t for t in all_tables if t.lower() == target_table.lower()), None)
        
        if actual_table_name:
            # Check if schema matches — if 'id' column is missing, recreate the table
            existing_cols = [col['name'] for col in insp.get_columns(actual_table_name)]
            if 'id' not in existing_cols:
                print(f"⚠️  Schema mismatch in {actual_table_name} — recreating table...")
                # Read existing data for OTHER cities
                # Fix: Quote table name to handle case-sensitivity issues
                other_cities_data = pd.read_sql(
                    text(f'SELECT * FROM "{actual_table_name}" WHERE "city" NOT IN :cities'),
                    con=conn,
                    params={"cities": tuple(SELECTED_CITIES)}
                )
                conn.commit()
                
                # Combine other cities data with new data
                rera_grand_to_save = rera_grand.copy()
                for col in rera_grand_to_save.columns:
                    if rera_grand_to_save[col].apply(lambda x: isinstance(x, (dict, list))).any():
                        rera_grand_to_save[col] = rera_grand_to_save[col].apply(
                            lambda x: json.dumps(x) if isinstance(x, (dict, list)) else x
                        )
                
                if not other_cities_data.empty:
                    # Align columns between old and new data
                    all_cols = list(dict.fromkeys(list(rera_grand_to_save.columns) + list(other_cities_data.columns)))
                    for col in all_cols:
                        if col not in rera_grand_to_save.columns:
                            rera_grand_to_save[col] = None
                        if col not in other_cities_data.columns:
                            other_cities_data[col] = None
                    combined = pd.concat([other_cities_data[all_cols], rera_grand_to_save[all_cols]], ignore_index=True)
                else:
                    combined = rera_grand_to_save
                
                combined.to_sql(target_table, con=conn, if_exists='replace', index=False)
                conn.commit()
                print(f"✅ Saved: {target_table} ({len(combined)} rows) [schema recreated]")
            else:
                # Schema is fine, do normal targeted replace
                print(f"🗑️  Replacing data for {', '.join(SELECTED_CITIES)} in {actual_table_name}...")
                conn.execute(
                    text(f'DELETE FROM "{actual_table_name}" WHERE "city" IN :cities'),
                    {"cities": tuple(SELECTED_CITIES)}
                )
                rera_grand_to_save = rera_grand.copy()
                for col in rera_grand_to_save.columns:
                    if rera_grand_to_save[col].apply(lambda x: isinstance(x, (dict, list))).any():
                        rera_grand_to_save[col] = rera_grand_to_save[col].apply(
                            lambda x: json.dumps(x) if isinstance(x, (dict, list)) else x
                        )
                rera_grand_to_save.to_sql(actual_table_name, con=conn, if_exists='append', index=False)
                conn.commit()
                print(f"✅ Saved: {target_table} ({len(rera_grand_to_save)} rows)")
        else:
            # Table doesn't exist yet, just create it
            save_to_db(rera_grand, target_table, if_exists='append')
else:
    # ALL cities — just replace everything
    save_to_db(rera_grand, target_table)



print("\n✓ All outputs saved to PostgreSQL successfully!")
print("  → city_overview_combined")
print("  → location_overview_combined")
print("  → project_wise_summary")
print("  → total_project_cum_rera_entry")

