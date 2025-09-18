import pandas as pd
from datetime import datetime 

# 📥 Charger le rapport généré par le Script 1
file_path = 'rapport_final.xlsx'
df = pd.read_excel(file_path)

# ✅ Renommer la colonne de montant
df.rename(columns={'Total Item Total (FCY)': 'Total_FCY'}, inplace=True)

# ✅ Convertir 'Source' en datetime directement
df['Source'] = pd.to_datetime(df['Source'])

# ✅ Lister les dates triées
sources = df.sort_values('Source')['Source'].unique()
print(f"Sources détectées : {sources}")

# ✅ DataFrame final
all_results = []

print(f"************ {sources[0]} *************")
# ✅ Cas particulier : un seul fichier
if len(sources) == 1:
    date_ref = sources[0]
    date1 = df['Date1'][0]
    date2 = df['Date2'][0]
    print(date1)
    df['Changement'] = df['Source'].apply(
        lambda x: 'lost client' if x == date1 else 'new client'
    )
    df['Comparaison'] = f'comparaison {date2} vs {date1}'
    df['Date'] =date1
    df['Execution_date'] = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    df['Total_FCY_1'] = df['Total_FCY'] if df['Changement'].iloc[0] == 'lost client' else 0
    df['Total_FCY_2'] = df['Total_FCY'] if df['Changement'].iloc[0] == 'new client' else 0
    df['Différence'] = df['Total_FCY_2'] - df['Total_FCY_1']
    
    final_cols = [
        'Customer Name', 'Recurring Invoice Name' , 'Comparaison', 'Date',
        'Total_FCY_1', 'Total_FCY_2', 'Différence', 'Changement', 'Execution_date'
    ]
    df = df[final_cols]
    df.to_excel('✅ rapport_multi_sources.xlsx', index=False)
    df.to_json('rapport_analyse.json', orient='records')
    print("✅ Rapport généré avec une seule source (cas spécial).")
    exit()



# 🔄 Boucler sur toutes les paires successives
for i in range(len(sources) - 1):
    source_1 = sources[i]
    source_2 = sources[i + 1]

    print(f"📊 Comparaison : {source_1.date()} - {source_2.date()}")

    # === Extraire les deux sous-ensembles ===
    df1 = df[df['Source'] == source_1].copy()
    df2 = df[df['Source'] == source_2].copy()

    # === Agrégation ===
    group_cols = ['Customer Name', 'Recurring Invoice Name']
    df1_agg = df1.groupby(group_cols)['Total_FCY'].sum().reset_index().rename(columns={'Total_FCY': 'Total_FCY_1'})
    df2_agg = df2.groupby(group_cols)['Total_FCY'].sum().reset_index().rename(columns={'Total_FCY': 'Total_FCY_2'})

    # === Fusion sur Customer Name + Invoice ===
    merged = pd.merge(df1_agg, df2_agg, on=group_cols, how='outer')

    # Flags pour détecter les absents
    merged['FCY1_is_null'] = merged['Total_FCY_1'].isna()
    merged['FCY2_is_null'] = merged['Total_FCY_2'].isna()

    # Remplacer NaN par 0
    merged['Total_FCY_1'] = merged['Total_FCY_1'].fillna(0)
    merged['Total_FCY_2'] = merged['Total_FCY_2'].fillna(0)

    # Calculer la différence
    merged['Différence'] = merged['Total_FCY_2'] - merged['Total_FCY_1']

    # Identifier les clients
    clients_file1 = set(df1_agg['Customer Name'])
    clients_file2 = set(df2_agg['Customer Name'])

    new_clients = clients_file2 - clients_file1
    lost_clients = clients_file1 - clients_file2
    clients_common = clients_file1 & clients_file2

    merged['Changement'] = None
    merged.loc[merged['Customer Name'].isin(new_clients), 'Changement'] = 'new client'
    merged.loc[merged['Customer Name'].isin(lost_clients), 'Changement'] = 'lost client'

    # Logique upsale/downsale pour factures identiques
    for client in clients_common:
        subset_client = merged[merged['Customer Name'] == client]
        for idx, row in subset_client.iterrows():
            if row['Changement'] is None:
                if not row['FCY1_is_null'] and not row['FCY2_is_null']:
                    if abs(row['Différence']) < 0.01:
                        merged.at[idx, 'Changement'] = 'no change'
                    elif row['Différence'] > 0:
                        merged.at[idx, 'Changement'] = 'upsale'
                    else:
                        merged.at[idx, 'Changement'] = 'downsale'
                elif row['FCY1_is_null'] and not row['FCY2_is_null']:
                    merged.at[idx, 'Changement'] = 'facture_nouvelle'
                elif not row['FCY1_is_null'] and row['FCY2_is_null']:
                    merged.at[idx, 'Changement'] = 'facture_annulée'

    # ✅ Cas "ancienne facture annulée + nouvelle facture créée"
    results_extra = []
    clients_to_clean = set()  # 👈 pour supprimer les faux new/lost clients

    for client in clients_common:
        old_invoices = df1_agg[df1_agg['Customer Name'] == client]
        new_invoices = df2_agg[df2_agg['Customer Name'] == client]

        if not old_invoices.empty and not new_invoices.empty:
            # Si le set de factures a changé pour ce client
            if set(old_invoices['Recurring Invoice Name']) != set(new_invoices['Recurring Invoice Name']):
                total_old = old_invoices['Total_FCY_1'].sum()
                total_new = new_invoices['Total_FCY_2'].sum()
                diff = total_new - total_old

                if abs(diff) > 0.01:
                    changement = 'upsale' if diff > 0 else 'downsale'
                    results_extra.append({
                        'Customer Name': client,
                        'Recurring Invoice Name': ', '.join(new_invoices['Recurring Invoice Name']),
                        'Comparaison': f'comparaison {source_2.date()} vs {source_1.date()}',
                        'Date': source_1.strftime("%d-%m-%Y"),
                        'Total_FCY_1': total_old,
                        'Total_FCY_2': total_new,
                        'Différence': diff,
                        'Changement': changement,
                        'Execution_date': datetime.now().strftime('%Y-%m-%d %H:%M:%S')
                    })
                    clients_to_clean.add(client)

    # 🔥 Supprimer les faux new client / lost client pour ces clients
    if clients_to_clean:
        merged = merged[~merged['Customer Name'].isin(clients_to_clean)]

    # Nettoyer merged (on garde que ce qui nous intéresse)
    merged = merged[merged['Changement'].isin(['upsale', 'downsale', 'new client', 'lost client'])]

    # Ajouter comparaison & date
    merged['Comparaison'] = f'comparaison {source_2.date()} vs {source_1.date()}'
    merged['Date'] = source_1.strftime("%d-%m-%Y")
    merged['Execution_date'] = datetime.now().strftime('%Y-%m-%d %H:%M:%S')

    # Colonnes finales
    final_cols = [
        'Customer Name',
        'Recurring Invoice Name',
       
        'Comparaison',
        'Date',
        'Total_FCY_1',
        'Total_FCY_2',
        'Différence',
        'Changement',
        'Execution_date'
    ]

    merged = merged[final_cols]

    # ✅ Ajouter les cas "facture annulée / nouvelle facture"
    if results_extra:
        merged = pd.concat([merged, pd.DataFrame(results_extra)[final_cols]], ignore_index=True)

    all_results.append(merged)
    print(all_results)

# ✅ Consolidation finale
final_df = pd.concat(all_results, ignore_index=True)

# ✅ Export
final_df.to_excel('✅ rapport_multi_sources.xlsx', index=False)
final_df.to_json('rapport_analyse.json', orient='columns')

print(f"✅ Rapport généré pour {len(sources)-1} comparaisons successives.")




# import pandas as pd
# from datetime import datetime

# # === Chargement du fichier Excel ===
# file_path = 'rapport_final.xlsx'
# df = pd.read_excel(file_path)

# # === Séparation des deux jeux de données par date ===
# df1 = df[df['Source'] == '30_juillet_2025'].copy()
# df2 = df[df['Source'] == '31_juillet_2025'].copy()

# # === Renommage des colonnes de montant ===
# df1.rename(columns={'Total Item Total (FCY)': 'Total_FCY_1'}, inplace=True)
# df2.rename(columns={'Total Item Total (FCY)': 'Total_FCY_2'}, inplace=True)

# # === Agrégation pour éviter doublons ===
# group_cols = ['Customer Name', 'Recurring Invoice Name']  # ajoute 'Recurring Invoice ID' si dispo

# df1_agg = df1.groupby(group_cols)['Total_FCY_1'].sum().reset_index()
# df2_agg = df2.groupby(group_cols)['Total_FCY_2'].sum().reset_index()

# # === Différence brute avant analyse ===
# total_fcy1 = df1_agg['Total_FCY_1'].sum()
# total_fcy2 = df2_agg['Total_FCY_2'].sum()
# diff_avant_analyse = total_fcy2 - total_fcy1
# print("✅ Différence brute avant analyse :", round(diff_avant_analyse, 2))

# # === Fusion des données agrégées ===
# merged = pd.merge(
#     df1_agg,
#     df2_agg,
#     on=group_cols,
#     how='outer'
# )

# # Marquer les valeurs absentes
# merged['FCY1_is_null'] = merged['Total_FCY_1'].isna()
# merged['FCY2_is_null'] = merged['Total_FCY_2'].isna()

# # Remplacer NaN par 0
# merged['Total_FCY_1'] = merged['Total_FCY_1'].fillna(0)
# merged['Total_FCY_2'] = merged['Total_FCY_2'].fillna(0)

# # Calcul de la différence
# merged['Différence'] = merged['Total_FCY_2'] - merged['Total_FCY_1']

# # === Fonction de détection des changements  ===
# def detect_change(row):
#     fcy1 = row['Total_FCY_1']
#     fcy2 = row['Total_FCY_2']
#     was_null_1 = row['FCY1_is_null']
#     was_null_2 = row['FCY2_is_null']
#     epsilon = 0.01

#     if was_null_1 and not was_null_2:
#         return 'new client'
#     elif not was_null_1 and was_null_2:
#         return 'lost client'
#     elif not was_null_1 and not was_null_2:
#         if abs(fcy2 - fcy1) < epsilon:
#             return 'no change'
#         elif fcy2 > fcy1:
#             return 'upsale'
#         elif fcy2 < fcy1:
#             return 'downsale'
#     else:
#         return 'no activity'

# merged['Changement'] = merged.apply(detect_change, axis=1)

# # Filtrer uniquement les changements pertinents
# merged = merged[merged['Changement'].isin(['upsale', 'downsale', 'new client', 'lost client'])]

# # Nettoyer colonnes temporaires
# merged.drop(columns=['FCY1_is_null', 'FCY2_is_null'], inplace=True)
# merged['Comparaison'] = 'comparaison 31 vs 30 juillet 2025'
# merged['Execution_date'] = datetime.now().strftime('%Y-%m-%d %H:%M:%S')

# # Colonnes finales
# final_cols = [
#     'Customer Name',
#     'Recurring Invoice Name',
#     'Comparaison',
#     'Total_FCY_1',
#     'Total_FCY_2',
#     'Différence',
#     'Changement',
#     'Execution_date'
# ]
# final_df = merged[final_cols]

# # Supprimer les différences négligeables
# final_df = final_df[final_df['Différence'].abs() > 0.01]

# # Exporter le fichier final
# final_df.to_excel('✅ rapport_final.xlsx', index=False)
# final_df.to_json('rapport_analyse.json', orient='columns')
# # Afficher résumé final
# sum_fcy1 = final_df['Total_FCY_1'].sum()
# sum_fcy2 = final_df['Total_FCY_2'].sum()
# diff_finale = sum_fcy2 - sum_fcy1

# print("\n=== Résumé final ===")
# print(f"💰 Somme FCY_1 : {round(sum_fcy1, 2)}")
# print(f"💰 Somme FCY_2 : {round(sum_fcy2, 2)}")
# print(f"🔍 Différence finale : {round(diff_finale, 2)}")
# print("✅ Rapport généré avec succès.")
