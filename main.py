import glob, os
import pandas as pd
from openpyxl import load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Font, PatternFill, Alignment

def load_data(input_pattern="input/*.xlsx"):
    files = glob.glob(input_pattern)
    if not files:
        raise FileNotFoundError(f"Aucun fichier trouvé avec le pattern {input_pattern}")
    df_list = []
    for file in files:
        df = pd.read_excel(file)  # lit la première feuille par défaut
        df_list.append(df)
    merged_df = pd.concat(df_list, ignore_index=True)  # fusion des DataFrames
    return merged_df

def calculate_metrics(df):
    expected_cols = {"Quantité", "Prix_Unitaire", "Client", "Produit"}
    if not expected_cols.issubset(df.columns):
        missing = expected_cols - set(df.columns)
        raise KeyError(f"Colonnes manquantes dans les données: {missing}")
    df["CA"] = df["Quantité"] * df["Prix_Unitaire"]
    total_ca = df["CA"].sum()                  # CA total
    nombre_ventes = len(df)                   # nombre de ventes (une ligne par vente)
    nombre_clients = df["Client"].nunique()   # clients uniques
    ca_par_produit = (df.groupby("Produit")["CA"]
                        .sum()
                        .sort_values(ascending=False))  # tri par CA décroissant
    meilleur_produit = ca_par_produit.idxmax()         # produit au CA max
    quantite_par_produit = df.groupby("Produit")["Quantité"].sum()
    produit_le_plus_vendu = quantite_par_produit.idxmax()  # produit à plus forte quantité
    # Construction du DataFrame des KPIs
    stats = {
        "CA Total": total_ca,
        "Nombre de ventes": nombre_ventes,
        "Nombre de clients": nombre_clients,
        "Meilleur produit": meilleur_produit,
        "Produit le plus vendu": produit_le_plus_vendu
    }
    stats_df = pd.DataFrame(list(stats.items()), columns=["Indicateur", "Valeur"])
    # DataFrame CA par produit
    ca_par_produit_df = ca_par_produit.reset_index()
    ca_par_produit_df.columns = ["Produit", "CA"]
    return df, stats_df, ca_par_produit_df

def export_excel(df, stats_df, ca_par_produit_df, output_file="output/report.xlsx"):
    os.makedirs(os.path.dirname(output_file), exist_ok=True)
    with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Ventes", index=False)
        ca_par_produit_df.to_excel(writer, sheet_name="Analyse Produits", index=False)
        stats_df.to_excel(writer, sheet_name="Dashboard", index=False)

def format_workbook(output_file="output/report.xlsx"):
    wb = load_workbook(output_file)
    # Police en gras sur les en-têtes, largeur auto sur toutes les feuilles
    for sheet in wb.worksheets:
        header_font = Font(bold=True)
        for cell in sheet[1]:
            cell.font = header_font
        for col in sheet.columns:
            max_length = max((len(str(cell.value)) for cell in col if cell.value), default=0)
            col_letter = col[0].column_letter
            sheet.column_dimensions[col_letter].width = max_length + 2
    # Feuille Dashboard : titre, styles et graphique
    ws = wb["Dashboard"]
    ws.insert_rows(1)  # insérer une ligne en haut pour le titre
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=2)
    title_cell = ws.cell(row=1, column=1)
    title_cell.value = "TABLEAU DE BORD DES VENTES"
    title_cell.font = Font(size=14, bold=True)
    title_cell.alignment = Alignment(horizontal="center")
    # Coloration des cellules KPI et format numérique
    fill_colors = ["FFEB9C", "C6EFCE"]  # couleurs alternées (jaune clair, vert clair)
    color_index = 0
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=1, max_col=2):
        if row[0].row == 2:
            # Style de l'en-tête (ligne 2 après insertion) : fond orange et gras
            for cell in row:
                cell.fill = PatternFill(fill_type="solid", start_color="FFD966")
                cell.font = Font(bold=True)
            continue
        # Appliquer couleur de fond alternée
        for cell in row:
            cell.fill = PatternFill(fill_type="solid", start_color=fill_colors[color_index % 2])
        # Formater le nombre en milliers avec séparateur
        val_cell = row[1]
        if isinstance(val_cell.value, (int, float)):
            val_cell.number_format = "#,##0"
        color_index += 1
    # Ajout du graphique : on prend les données de la feuille Analyse Produits
    chart = BarChart()
    chart.title = "CA par produit"
    chart.y_axis.title = "Chiffre d'affaires"
    chart.x_axis.title = "Produit"
    data_ws = wb["Analyse Produits"]
    max_row = data_ws.max_row
    data_ref = Reference(data_ws, min_col=2, min_row=1, max_row=max_row)
    cat_ref = Reference(data_ws, min_col=1, min_row=2, max_row=max_row)
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cat_ref)
    ws.add_chart(chart, "D2")
    wb.save(output_file)

def main():
    print("Chargement des fichiers Excel…")
    merged_df = load_data("input/*.xlsx")            # lecture des données (1ère feuille de chaque fichier)
    print("Calcul des KPIs…")
    merged_df, stats_df, ca_par_produit_df = calculate_metrics(merged_df)
    print("Export vers Excel…")
    export_excel(merged_df, stats_df, ca_par_produit_df, output_file="output/report.xlsx")
    print("Mise en forme et ajout du graphique…")
    format_workbook(output_file="output/report.xlsx")
    print("Rapport créé avec succès.")

if __name__ == "__main__":
    main()
