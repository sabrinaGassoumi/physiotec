import pandas as pd
import os
from datetime import datetime

#  Dossier où sont stockés les fichiers Excel
folder_path = r'.\données_physio'

#  Colonnes à comparer
compare_cols = ['Customer Name', 'Recurring Invoice Name'  , 'Total Item Total (FCY)']

def normalize_row(row):
    """Nettoyer chaque ligne pour comparer proprement"""
    cleaned = []
    for col in compare_cols:
        val = row.get(col, None)
        if pd.isna(val):
            cleaned.append('')
        elif isinstance(val, str):
            cleaned.append(val.strip().lower())
        elif isinstance(val, (int, float)):
            cleaned.append(f"{round(float(val), 2):.2f}")
        else:
            cleaned.append(str(val).strip().lower())
    return '|'.join(cleaned)

#  Lister tous les fichiers Excel (nommés comme 02-07-2025.xlsx)
files = [f for f in os.listdir(folder_path) if f.endswith('.xlsx')]

# Trier les fichiers par date dans leur nom
files = sorted(files, key=lambda x: pd.to_datetime(os.path.splitext(x)[0], format="%d-%m-%Y"))

#  DataFrame final vide
final_diff_all = pd.DataFrame()

#  Date d'exécution
execution_date = datetime.now().strftime('%Y-%m-%d')

for i in range(len(files) - 1):
    file1 = files[i]
    file2 = files[i + 1]

    #  Charger les fichiers
    df1 = pd.read_excel(os.path.join(folder_path, file1))
    df2 = pd.read_excel(os.path.join(folder_path, file2))

    #  Normaliser les lignes
    df1['__compare_key__'] = df1.apply(normalize_row, axis=1)
    df2['__compare_key__'] = df2.apply(normalize_row, axis=1)

    set1 = set(df1['__compare_key__'])
    set2 = set(df2['__compare_key__'])

    only_in_1_keys = set1 - set2
    only_in_2_keys = set2 - set1

    only_in_file1 = df1[df1['__compare_key__'].isin(only_in_1_keys)].copy()
    only_in_file2 = df2[df2['__compare_key__'].isin(only_in_2_keys)].copy()

    #  Transformer Source en vraie date
    only_in_file1['Source'] = pd.to_datetime(os.path.splitext(file1)[0], format="%d-%m-%Y")
    only_in_file2['Source'] = pd.to_datetime(os.path.splitext(file2)[0], format="%d-%m-%Y")

    #  Concaténer les différences
    diff = pd.concat([only_in_file1, only_in_file2], ignore_index=True)

    # Ajouter la date d'exécution & le label de comparaison
    diff['Execution_date'] = execution_date
    diff['Date1'] = os.path.splitext(file1)[0]
    diff['Date2'] = os.path.splitext(file2)[0]
    diff["Comparaison"] = f"Comparaison entre {os.path.splitext(file2)[0]} et {os.path.splitext(file1)[0]}"

    # 🧹 Nettoyage
    diff.drop(columns=['__compare_key__'], inplace=True)
    diff = diff.dropna(subset=['Customer Name', 'Recurring Invoice Name'])

    # Conserver uniquement colonnes utiles
    cols_to_keep = compare_cols + ['Source', 'Execution_date', 'Comparaison' , 'Date1' , 'Date2']
    diff = diff[cols_to_keep]

    #  Ajouter au DataFrame global
    final_diff_all = pd.concat([final_diff_all, diff], ignore_index=True)

#  Export final
final_diff_all.reset_index(drop=True, inplace=True)
final_diff_all.to_json('rapport_final.json', orient='columns')
final_diff_all.to_excel('rapport_final.xlsx', index=False)

print("✅ Comparaison terminée. Résultats enregistrés dans rapport_final.xlsx & rapport_final.json")


# import pandas as pd
# import os
# from datetime import datetime

# # Dossier où sont stockés les fichiers Excel
# folder_path = r'.\données_physio'

# # Colonnes à comparer
# compare_cols = [
#     'Customer Name',
#     'Recurring Invoice Name',
#     'Total Item Total (FCY)',
# ]

# def normalize_row(row):
#     cleaned = []
#     for col in compare_cols:
#         val = row.get(col, None)
#         if pd.isna(val):
#             cleaned.append('')
#         elif 'date' in col.lower():
#             try:
#                 val = pd.to_datetime(val).strftime('%Y-%m-%d')
#             except:
#                 val = ''
#             cleaned.append(val)
#         elif isinstance(val, str):
#             cleaned.append(val.strip().lower())
#         elif isinstance(val, (int, float)):
#             cleaned.append(f"{round(float(val), 2):.2f}")
#         else:
#             cleaned.append(str(val).strip().lower())
#     return '|'.join(cleaned)

# # Lister tous les fichiers Excel dans le dossier
# files = [f for f in os.listdir(folder_path) if f.endswith('.xlsx')]

# # Trier les fichiers par date extraite du nom (ex: "22_juin_2025.xlsx")
# def extract_date(filename):
#     # Extrait la partie date, exemple '22_juin_2025'
#     base = os.path.splitext(filename)[0]
#     # Transformer '22_juin_2025' en datetime
#     # Pour ce faire, on peut parser la date avec strptime avec un mapping mois FR -> numéro
#     # On va simplifier en remplaçant le mois FR par son numéro
#     mois_map = {
#         'janvier':1, 'février':2, 'mars':3, 'avril':4, 'mai':5, 'juin':6,
#         'juillet':7, 'août':8, 'septembre':9, 'octobre':10, 'novembre':11, 'décembre':12
#     }
#     try:
#         parts = base.split('_')
#         day = int(parts[0])
#         month_str = parts[1].lower()
#         year = int(parts[2])
#         month = mois_map.get(month_str, 1)
#         return datetime(year, month, day)
#     except:
#         return datetime.min

# files = sorted(files, key=extract_date)

# # Préparer dataframe final vide
# final_diff_all = pd.DataFrame()

# # Date d'exécution
# execution_date = datetime.now().strftime('%Y-%m-%d')

# for i in range(len(files) - 1):
#     file1 = files[i]
#     file2 = files[i+1]

#     # Charger les fichiers
#     df1 = pd.read_excel(os.path.join(folder_path, file1))
#     df2 = pd.read_excel(os.path.join(folder_path, file2))

#     # Normaliser
#     df1['__compare_key__'] = df1.apply(normalize_row, axis=1)
#     df2['__compare_key__'] = df2.apply(normalize_row, axis=1)

#     set1 = set(df1['__compare_key__'])
#     set2 = set(df2['__compare_key__'])

#     only_in_1_keys = set1 - set2
#     only_in_2_keys = set2 - set1

#     only_in_file1 = df1[df1['__compare_key__'].isin(only_in_1_keys)].copy()
#     only_in_file2 = df2[df2['__compare_key__'].isin(only_in_2_keys)].copy()

#     # Mettre dans 'Source' le nom du fichier sans extension
#     only_in_file1['Source'] = os.path.splitext(file1)[0]
#     only_in_file2['Source'] = os.path.splitext(file2)[0]

#     # Concaténer les différences
#     diff = pd.concat([only_in_file1, only_in_file2], ignore_index=True)

#     # Ajouter la date d'execution
#     diff['Execution_date'] = execution_date

# # Ajouter la colonne comparaison
#     comparison_label = f"Comparaison entre {os.path.splitext(file2)[0]} et {os.path.splitext(file1)[0]}"
#     diff["Comparaison"] = comparison_label

#     # Enlever colonne temporaire
#     diff.drop(columns=['__compare_key__'], inplace=True)
#     diff = diff.dropna(subset=['Customer Name', 'Recurring Invoice Name'])

#     # Conserver uniquement colonnes intéressantes + Source + Execution_date
#     cols_to_keep = compare_cols + ['Source', 'Execution_date', 'Comparaison']
#     diff = diff[cols_to_keep]

#     # Ajouter au dataframe final
#     final_diff_all = pd.concat([final_diff_all, diff], ignore_index=True)

# # Sauvegarder en JSON
# #final_diff_all.to_json('rapport_final.json', orient='records', force_ascii=False, indent=2)
# final_diff_all.reset_index(drop=True, inplace=True)
# final_diff_all.to_json('rapport_final.json', orient='columns')
# final_diff_all.to_excel('rapport_final.xlsx', index=False)
# diff = final_diff_all[final_diff_all['Source'] == '31_juillet_2025']['Total Item Total (FCY)'].sum() - final_diff_all[final_diff_all['Source'] == '30_juillet_2025']['Total Item Total (FCY)'].sum()
# print(diff)
# print("✅ Comparaison terminée. Résultats enregistrés dans rapport_final.json")
