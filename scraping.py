# ==============================
# Importation des bibliothèques
# ==============================
import streamlit as st              # UI web interactive
import pandas as pd                 # Manipulation de données
from bs4 import BeautifulSoup as bs # Parsing HTML
from requests import get            # Requêtes HTTP
import time                         # Pause pour respecter le serveur
import re                           # Nettoyage avec regex (ex: prix FCFA)
import matplotlib.pyplot as plt     # Graphiques
import os                           # Fichiers/dossiers locaux
from io import BytesIO              # Buffer mémoire pour export Excel

# ============================================================
# 1) FONCTIONS DE SCRAPING (VOITURES, MOTOS, LOCATIONS)
#    - Chaque fonction prend n_pages
#    - Affiche une barre de progression
#    - Retourne un DataFrame pandas
# ============================================================

def scrape_voitures(n_pages=5):
    """
    Scrape les annonces de voitures.
    - Parcourt https://dakar-auto.com/senegal/voitures-{page}
    - Extrait: marque, année, prix, adresse, propriétaire
    """
    df = pd.DataFrame()
    progress = st.progress(0)
    status = st.empty()

    for index_page in range(1, n_pages + 1):
        url = f"https://dakar-auto.com/senegal/voitures-{index_page}"
        res = get(url)
        soup = bs(res.content, "html.parser")

        containers = soup.find_all("div", "listing-card__content__inner")
        data = []

        for container in containers:
            try:
                # Titre: "Toyota Corolla 2018" => marque + année
                title_element = container.find("h2", "listing-card__header__title")
                if not title_element:
                    continue
                title = title_element.get_text(strip=True)
                title_parts = title.rsplit(" ", 1)
                if len(title_parts) == 2 and title_parts[1].isdigit():
                    marque, annee = title_parts[0], title_parts[1]
                else:
                    marque, annee = title, None

                # Prix (nettoyage si FCFA)
                prix_element = container.find("h3", "listing-card__header__price")
                prix = prix_element.get_text(strip=True) if prix_element else "Non spécifié"
                if "fcfa" in prix.lower():
                    digits = re.sub(r"[^\d]", "", prix)
                    prix = f"{int(digits):,} FCFA".replace(",", " ") if digits else prix

                # Adresse (ville + province si présents)
                town = container.find("span", "town-suburb")
                province = container.find("span", "province")
                adresse = f"{town.get_text(strip=True) if town else ''} {province.get_text(strip=True) if province else ''}".strip() or "Non spécifiée"

                # Propriétaire
                proprietaire_element = container.find("p", "time-author")
                proprietaire = proprietaire_element.get_text(strip=True).replace("Par ", "") if proprietaire_element else "Non spécifié"

                data.append({
                    "marque": marque,
                    "annee": annee,
                    "prix": prix,
                    "adresse": adresse,
                    "proprietaire": proprietaire
                })
            except Exception:
                # On ignore l'annonce en erreur et on continue
                continue

        if data:
            df = pd.concat([df, pd.DataFrame(data)], ignore_index=True)

        # Progression UI
        progress.progress(index_page / n_pages)
        status.text(f"Scraping voitures: page {index_page}/{n_pages}")
        time.sleep(1)

    status.text("✅ Scraping Voitures terminé")
    return df


def scrape_motos(n_pages=5):
    """
    Scrape les annonces de motos/scooters.
    - Parcourt https://dakar-auto.com/senegal/motos-and-scooters-{page}
    - Extrait: marque, année, prix, adresse, propriétaire
    """
    df = pd.DataFrame()
    progress = st.progress(0)
    status = st.empty()

    for index_page in range(1, n_pages + 1):
        url = f"https://dakar-auto.com/senegal/motos-and-scooters-{index_page}"
        res = get(url)
        soup = bs(res.content, "html.parser")

        containers = soup.find_all("div", "listing-card__content__inner")
        data = []

        for container in containers:
            try:
                # Titre: ex "Yamaha Aerox 2018"
                title = container.find("h2", "listing-card__header__title").get_text(strip=True)
                parts = title.split()
                annee = parts[-1] if parts[-1].isdigit() else None
                marque = " ".join(parts[:-1]) if annee else title

                # Prix (nettoyage si FCFA)
                prix = container.find("h3", "listing-card__header__price").get_text(strip=True)
                if "fcfa" in prix.lower():
                    digits = re.sub(r"[^\d]", "", prix)
                    prix = f"{int(digits):,} FCFA".replace(",", " ") if digits else prix

                # Adresse
                town_el = container.find("span", "town-suburb")
                prov_el = container.find("span", "province")
                town = town_el.get_text(strip=True) if town_el else ""
                province = prov_el.get_text(strip=True) if prov_el else ""
                adresse = f"{town} {province}".strip() or "Non spécifiée"

                # Propriétaire
                proprietaire = container.find("p", "time-author")
                proprietaire = proprietaire.get_text(strip=True).replace("Par ", "") if proprietaire else "Non spécifié"

                data.append({
                    "marque": marque,
                    "annee": annee,
                    "prix": prix,
                    "adresse": adresse,
                    "proprietaire": proprietaire
                })
            except Exception:
                continue

        if data:
            df = pd.concat([df, pd.DataFrame(data)], ignore_index=True)

        progress.progress(index_page / n_pages)
        status.text(f"Scraping motos: page {index_page}/{n_pages}")
        time.sleep(1)

    status.text("✅ Scraping Motos terminé")
    return df


def scrape_locations(n_pages=5):
    """
    Scrape les annonces de location de voitures.
    - Parcourt https://dakar-auto.com/senegal/location-de-voitures-19?page={page}
    - Extrait: marque, année, prix, adresse, propriétaire
    """
    df = pd.DataFrame()
    BASE_URL = "https://dakar-auto.com/senegal/location-de-voitures-19"
    progress = st.progress(0)
    status = st.empty()

    for page in range(1, n_pages + 1):
        url = f"{BASE_URL}?page={page}"
        res = get(url)
        soup = bs(res.content, "html.parser")

        containers = soup.find_all("div", "listing-card__content__inner")
        data = []

        for container in containers:
            try:
                # Titre => marque + année si possible
                title_tag = container.find("h2", "listing-card__header__title")
                title = title_tag.get_text(strip=True) if title_tag else None
                if title:
                    parts = title.split(" ")
                    annee = parts[-1]
                    marque = " ".join(parts[:-1])
                else:
                    marque, annee = None, None

                # Prix (nettoyage si FCFA)
                prix_tag = container.find("h3", "listing-card__header__price")
                prix = prix_tag.get_text(strip=True) if prix_tag else "Non spécifié"
                if "fcfa" in prix.lower():
                    digits = re.sub(r"[^\d]", "", prix)
                    prix = f"{int(digits):,} FCFA".replace(",", " ") if digits else prix

                # Adresse
                town_tag = container.find("span", "town-suburb")
                prov_tag = container.find("span", "province")
                town = town_tag.get_text(strip=True) if town_tag else ""
                province = prov_tag.get_text(strip=True) if prov_tag else ""
                adresse = f"{town} {province}".strip() or "Non spécifiée"

                # Propriétaire
                proprietaire_tag = container.find("p", "time-author")
                proprietaire = proprietaire_tag.get_text(strip=True).replace("Par ", "") if proprietaire_tag else "Non spécifié"

                data.append({
                    "marque": marque,
                    "annee": annee,
                    "prix": prix,
                    "adresse": adresse,
                    "proprietaire": proprietaire
                })
            except Exception:
                continue

        if data:
            df = pd.concat([df, pd.DataFrame(data)], ignore_index=True)

        progress.progress(page / n_pages)
        status.text(f"Scraping locations: page {page}/{n_pages}")
        time.sleep(1)

    status.text("✅ Scraping Locations terminé")
    return df

# ============================================================
# 2) INTERFACE STREAMLIT: MENU À 4 BOUTONS
#    - Scraping (exécute une des 3 fonctions)
#    - Graphiques (visualisations interactives)
#    - Télécharger données (depuis dossier local)
#    - Évaluer l'application (lien KoboCollect / Google Forms)
# ============================================================

st.title("🚗 Dakar Auto Scraper")

menu = st.sidebar.radio(
    "Menu principal :",
    ["Scraping", "Graphiques", "Télécharger données", "Évaluer l'application"]
)

# -------------------------------
# Onglet 1: Scraping
# -------------------------------
if menu == "Scraping":
    st.subheader("Scraping des annonces")
    option = st.selectbox("Choisissez la catégorie :", ["Voitures", "Motos", "Locations"])

    # Nombre de pages (jusqu'à 2000) + avertissement si > 50
    n_pages = st.number_input("Nombre de pages à scraper :", min_value=1, max_value=2000, value=5)
    if n_pages > 50:
        st.warning("⚠️ Scraper plus de 50 pages peut prendre beaucoup de temps.")

    # Choix du format de téléchargement après scraping
    download_format = st.radio("Format de téléchargement :", ["CSV", "Excel"], horizontal=True)

    # Bouton d'exécution
    if st.button("Lancer le scraping"):
        if option == "Voitures":
            df = scrape_voitures(n_pages)
            out_name = "voitures_dakar_auto"
        elif option == "Motos":
            df = scrape_motos(n_pages)
            out_name = "motos_dakar_auto"
        else:
            df = scrape_locations(n_pages)
            out_name = "locations_dakar_auto"

        # Stockage dans la session pour les autres onglets
        st.session_state["scraped_data"] = df

        st.success(f"Scraping terminé ! Nombre d'annonces : {len(df)}")
        st.dataframe(df.head(20))

        # Téléchargement en CSV/Excel
        if download_format == "CSV":
            csv = df.to_csv(index=False).encode("utf-8")
            st.download_button("📥 Télécharger en CSV", csv, f"{out_name}.csv", "text/csv")
        else:
            buffer = BytesIO()
            with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
                df.to_excel(writer, index=False, sheet_name="donnees")
            st.download_button(
                "📥 Télécharger en Excel",
                buffer.getvalue(),
                f"{out_name}.xlsx",
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

# -------------------------------
# Onglet 2: Graphiques interactifs
# -------------------------------
elif menu == "Graphiques":
    st.subheader("📊 Visualisation interactive des données scrapées")
    if "scraped_data" not in st.session_state:
        st.info("⚠️ Aucune donnée scrapée pour l’instant. Veuillez aller dans l’onglet Scraping.")
    else:
        df = st.session_state["scraped_data"]

        st.write("Aperçu des données :")
        st.dataframe(df.head())

        # Choix de la colonne et du type de graphique
        colonne = st.selectbox("Choisissez la colonne à analyser :", df.columns)
        chart_type = st.selectbox("Choisissez le type de graphique :", ["Barres", "Camembert", "Histogramme"])

        # Graphiques de fréquence (Barres/Camembert)
        if chart_type in ["Barres", "Camembert"]:
            counts = df[colonne].astype(str).value_counts()
            fig, ax = plt.subplots()
            if chart_type == "Barres":
                counts.plot(kind="bar", ax=ax, color="#1f77b4")
                ax.set_ylabel("Fréquence")
            else:
                counts.plot(kind="pie", autopct="%1.1f%%", ax=ax, cmap="Set3")
                ax.set_ylabel("")
            ax.set_title(f"Répartition par {colonne}")
            st.pyplot(fig)

        # Histogramme (tentative conversion numérique, utile pour prix)
        elif chart_type == "Histogramme":
            try:
                series = df[colonne]
                if series.dtype == "object":
                    series = (series
                              .str.replace("FCFA", "", regex=False)
                              .str.replace(" ", "", regex=False)
                              .str.replace(",", "", regex=False))
                numeric_col = pd.to_numeric(series, errors="coerce")
                fig, ax = plt.subplots()
                numeric_col.dropna().plot(kind="hist", bins=10, ax=ax, color="#ff7f0e")
                ax.set_xlabel(colonne)
                ax.set_title(f"Distribution de {colonne}")
                st.pyplot(fig)
            except Exception:
                st.error("Impossible de créer un histogramme sur cette colonne (non numérique).")

# -------------------------------
# Onglet 3: Télécharger données (dossier local)
# -------------------------------
elif menu == "Télécharger données":
    st.subheader("📥 Télécharger des fichiers scrapés depuis un dossier local")
    # Saisir le dossier (par défaut: dossier courant)
    dossier = st.text_input("Chemin du dossier contenant les données :", "./")
    if os.path.exists(dossier):
        # Liste des fichiers CSV/Excel présents
        fichiers = [f for f in os.listdir(dossier) if f.lower().endswith((".csv", ".xlsx"))]
        if fichiers:
            choix_fichier = st.selectbox("Choisissez un fichier :", fichiers)
            full_path = os.path.join(dossier, choix_fichier)
            # Bouton de téléchargement direct du fichier choisi
            with open(full_path, "rb") as f:
                st.download_button("Télécharger", f, file_name=choix_fichier)
        else:
            st.info("Aucun fichier CSV ou Excel trouvé dans ce dossier.")
    else:
        st.error("Dossier introuvable. Vérifiez le chemin indiqué.")

# -------------------------------
# Onglet 4: Évaluer l'application (liens formulaires)
# -------------------------------
elif menu == "Évaluer l'application":
    st.subheader("📝 Évaluation de l’application")
    choix_eval = st.radio("Choisissez le formulaire :", ["KoboCollect", "Google Forms"], horizontal=True)

    # Affichage des liens vers les formulaires (à remplacer par tes liens réels)
    if choix_eval == "KoboCollect":
        st.markdown("[👉 Ouvrir le formulaire KoboCollect](https://ee.kobotoolbox.org/)")
        st.info("Remplace ce lien par l'URL exacte de ton questionnaire KoboCollect.")
    else:
        st.markdown("[👉 Ouvrir le formulaire Google Forms](https://forms.google.com)")
        st.info("Remplace ce lien par l'URL exacte de ton Google Forms.")
