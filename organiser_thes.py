# Range les thés des pages Palais des Thés téléchargées (.html) dans un fichier Excel.
# Usage : python organiser_thes.py   (lit les pages du dossier Pages_thes, à côté du script)
import json
import sys
from pathlib import Path

import pandas as pd
from bs4 import BeautifulSoup

TYPES = {"green_tea": "Thé vert", "black_tea": "Thé noir", "white_tea": "Thé blanc",
         "oolong_tea": "Oolong", "pu_erh": "Pu Erh", "dark_tea": "Thé sombre",
         "matcha": "Matcha", "mate": "Maté"}

dossier = Path(__file__).parent / "Pages_thes"
lignes = []
for fichier in dossier.glob("*.html"):
    soup = BeautifulSoup(fichier.read_text(encoding="utf-8"), "html.parser")

    # Formats (vrac, sachets, boîte...) et leur prix, rangés par id produit
    formats = {}
    for script in soup.find_all("script", type="text/x-magento-init"):
        for cle, val in json.loads(script.string or "{}").items():
            if cle.startswith("[data-role=swatch-option-"):
                cfg = val["Magento_Swatches/js/swatch-renderer"]["jsonConfig"]
                formats[cfg["productId"]] = [
                    (opt["label"], cfg["optionPrices"][opt["products"][0]]["finalPrice"]["amount"])
                    for attr in cfg["attributes"].values() for opt in attr["options"] if opt["products"]]

    for produit in soup.select("li.product-item"):
        bloc = produit.select_one("[data-mage-init]")
        if not bloc:
            continue  # bandeau promo
        infos = next(iter(json.loads(bloc["data-mage-init"]).values()))["itemData"]
        if infos.get("item_category3") not in TYPES:
            continue  # accessoire, coffret...
        id_produit = produit.select_one("[data-product-id]")
        description = produit.select_one(".product-item-caption")
        lien = produit.select_one("a.product-item-link")
        for nom_format, prix in formats.get(id_produit and id_produit["data-product-id"], [("", infos["price"])]):
            lignes.append({
                "Type": TYPES[infos["item_category3"]],
                "Thé": infos["item_name"],
                "Description": description.get_text(strip=True) if description else "",
                "Origine": infos.get("item_category5", ""),
                "Format": nom_format,
                "Prix (€)": round(float(prix), 2),
                "Lien": lien["href"] if lien else "",
            })

if not lignes:
    sys.exit(f"Aucun thé trouvé dans {dossier.resolve()} : vérifiez que les pages .html y sont.")

df = pd.DataFrame(lignes).drop_duplicates().sort_values(["Type", "Thé", "Prix (€)"])

with pd.ExcelWriter("thes_palais_des_thes.xlsx") as excel:
    df.to_excel(excel, sheet_name="Tous les thés", index=False)
    for type_the, groupe in df.groupby("Type"):
        groupe.to_excel(excel, sheet_name=type_the, index=False)

print(f"{df['Thé'].nunique()} thés, {len(df)} formats -> thes_palais_des_thes.xlsx")
