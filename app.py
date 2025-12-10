from flask import Flask, render_template, request, redirect, url_for, jsonify, session, send_file
from datetime import datetime
import os
import sys
import re
import pandas as pd
from openpyxl import load_workbook
from latex_generator import LatexGenerator
import shutil
import json

app = Flask(__name__)
app.secret_key = 'votre_cle_secrete'  # Nécessaire pour la session


CONFIG_FILE = "config.json"

def load_config():
    """
    Lit le fichier config.json et retourne son contenu sous forme de dictionnaire.
    """
    try:
        with open(CONFIG_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    except (FileNotFoundError, json.JSONDecodeError):
        # Si le fichier n'existe pas, on retourne un chemin par défaut
        return {"base_dir": r"C:\Users\yasse\Documents\archive_pv"}

def save_config(config):
    """
    Enregistre le dictionnaire `config` dans config.json.
    """
    with open(CONFIG_FILE, "w", encoding="utf-8") as f:
        json.dump(config, f, indent=4)

def resource_path(relative_path):
    """Permet de lire les fichiers depuis le .exe ou en mode dev"""
    try:
        base_path = sys._MEIPASS  # Dossier temporaire du .exe
    except Exception:
        base_path = os.path.abspath(".")

    return os.path.join(base_path, relative_path)


@app.route('/shutdown', methods=['POST'])
def shutdown():
    # Optionnel : log pour voir si la route est appelée
    print("Fermeture demandée depuis l'interface web.")
    os._exit(0)  # Termine immédiatement le process


# Vérification produits.xlsx
df_produits = pd.read_excel(resource_path("data/produits.xlsx"), engine="openpyxl")
assert "Nomenclature" in df_produits.columns, "Colonne 'Nomenclature' manquante dans produits.xlsx"
assert "Designation" in df_produits.columns, "Colonne 'Designation' manquante dans produits.xlsx"

# Vérification marches.xlsx
df_marches = pd.read_excel(resource_path("data/marches.xlsx"), engine="openpyxl")
assert "COMMANDE" in df_marches.columns, "Colonne 'Marché' manquante dans marches.xlsx"
assert "FOURNISSEUR" in df_marches.columns, "Colonne 'Fournisseur' manquante dans marches.xlsx"

# Route API pour rechercher un fournisseur par marché
@app.route("/api/recherche_fournisseur", methods=["POST"])
def recherche_fournisseur():
    try:
        print("=== DÉBUT RECHERCHE FOURNISSEUR ===")

        # Récupérer la valeur envoyée depuis le formulaire ou JSON
        data = request.get_json()
        print(f"Données reçues: {data}")
        
        execute_du = data.get('execute_du', '').strip()
        
        print(f"execute_du: '{execute_du}'")
        
        # Vérification si la valeur est bien fournie
        if not execute_du:
            print("Champs manquants")
            return jsonify({"success": False, "message": "Valeur 'executer_du' manquante"})
        
        # Lecture du fichier marches.xlsx
        marches_xlsx = pd.read_excel(resource_path("data/marches.xlsx"), engine="openpyxl")
        print(f"Fichier marches.xlsx lu, {len(marches_xlsx)} lignes")
        

        # Normalisation des champs pour éviter les erreurs de casse ou d'espaces
        execute_du_normalise = execute_du.strip().lower()
        marches_xlsx['COMMANDE'] = marches_xlsx['COMMANDE'].astype(str).str.strip().str.lower()

        # Recherche du marché correspondant
        row_marche = marches_xlsx[
            (marches_xlsx['COMMANDE'] == execute_du_normalise)
        ]
        
        print(f"Résultats de recherche: {len(row_marche)} lignes trouvées")
        
        if not row_marche.empty:
            fournisseur = row_marche.iloc[0]["FOURNISSEUR"]
            execute_unite = row_marche.iloc[0]["UNITE"]
            print(f"Fournisseur trouvé: {fournisseur}")
            return jsonify({
                "success": True, 
                "fournisseur": fournisseur,
                "execute_unite": execute_unite,
                "message": f"Fournisseur trouvé : {fournisseur}"
            })
        else:
            print("Aucun fournisseur trouvé")
            return jsonify({
                "success": False, 
                "message": "Aucun fournisseur trouvé pour ce marché"
            })
            
    except Exception as e:
        print(f"Erreur: {e}")
        return jsonify({"success": False, "message": f"Erreur lors de la recherche : {str(e)}"})

# Route API pour rechercher une designation par nomenclature
@app.route("/api/recherche_designation", methods=["POST"])
def recherche_designation():
    try:
        print("=== DÉBUT RECHERCHE DESIGNATION ===")
        data = request.get_json()
        print(f"Données reçues: {data}")
        
        nomenclature = data.get('nomenclature', '').strip()
        print(f"nomenclature: '{nomenclature}'")
        
        if not nomenclature:
            print("Nomenclature manquante")
            return jsonify({"success": False, "message": "La nomenclature est requise"})
        
        # Lecture du fichier produits.xlsx
        produits_xlsx = pd.read_excel(resource_path("data/produits.xlsx"), engine="openpyxl")
        print(f"Fichier produits.xlsx lu, {len(produits_xlsx)} lignes")
        
        # Recherche de la nomenclature
        row_produit = produits_xlsx[produits_xlsx["Nomenclature"] == nomenclature]
        print(f"Résultats de recherche: {len(row_produit)} lignes trouvées")
        
        if not row_produit.empty:
            designation = row_produit.iloc[0]["Designation"]
            print(f"Designation trouvée: {designation}")
            return jsonify({
                "success": True, 
                "designation": designation,
                "message": f"Designation trouvée : {designation}"
            })
        else:
            print("Aucune designation trouvée")
            return jsonify({
                "success": False, 
                "message": "Aucune designation trouvée pour cette nomenclature"
            })
            
    except Exception as e:
        print(f"Erreur: {e}")
        return jsonify({"success": False, "message": f"Erreur lors de la recherche : {str(e)}"})


@app.route("/")
def accueil():
    return redirect(url_for("formulaire"))

@app.route("/formulaire", methods=["GET", "POST"])
def formulaire():
    # On récupère les données de la session si elles existent
    form_data = session.pop('last_form_data', None)
    pdf_generated = session.pop('pdf_generated', None)

    if form_data:
        # On sauvegarde temporairement les données pour les actions (modifier, sauvegarder)
        session['temp_form_data'] = form_data
    else:
        # C'est un rafraîchissement ou une nouvelle visite, on nettoie les données temporaires
        session.pop('temp_form_data', None)
        
    #  Définition du dossier de base et des sous-dossiers
    config = load_config()
    base_dir = config["base_dir"]
    subfolder_map = {
        "doc1": "pv_prarticle",
        "doc2": "pv_prsimple",
        "doc3": "pv_difinitif"
    }

    #  Type actif (utilisé dans le formulaire s'il existe déjà)
    type_document = form_data.get("type_document") if form_data else "doc1"
    subfolder = subfolder_map.get(type_document, "documents_autres")
    folder_path = os.path.join(base_dir, subfolder)

    #  Chercher le dernier numéro utilisé dans les fichiers du dossier
    last_number = 0
    pattern = re.compile(r"N°(\d+)_")  # Extrait le nombre après "N°"

    if os.path.exists(folder_path):
        for filename in os.listdir(folder_path):
            match = pattern.search(filename)
            if match:
                number = int(match.group(1))
                last_number = max(last_number, number)

    #  Numéro proposé automatiquement
    suggested_numero = last_number + 1

    return render_template("formulaire.html",
                           form_data=form_data,
                           pdf_generated=pdf_generated,
                           suggested_numero=suggested_numero,
                           selected_type=type_document)



@app.route("/document", methods=["POST"])
def document():
    import pandas as pd
    # Lecture des fichiers Excel
    try:
        produits_xlsx = pd.read_excel(resource_path("data/produits.xlsx"), engine="openpyxl")
        marches_xlsx = pd.read_excel(resource_path("data/marches.xlsx"), engine="openpyxl")
    except Exception as e:
        print(f"Erreur lors de la lecture des fichiers Excel: {e}")
        produits_xlsx = pd.DataFrame(columns=["Nomenclature", "Designation"])
        marches_xlsx = pd.DataFrame(columns=["COMMANDE", "UNITE", "FOURNISSEUR"])

    # Récupération des données du formulaire
    type_document = request.form.get("type_document", "doc1")
    numero_doc = request.form.get("numero_doc", "")
    fournisseur = request.form.get("fournisseur", "")
    execute_du = request.form.get("execute_du", "")
    execute_unite = request.form.get("execute_unite", "")
    date_doc = request.form.get("date_doc", "")

    # Champs spécifiques doc1
    bon_livraison = request.form.get("bon_livraison", "")
    date_bon_livraison = request.form.get("date_bon_livraison", "")
    article = request.form.get("article", "")
    chapitre = request.form.get("chapitre", "")

    # Récupération des listes
    nomenclatures = request.form.getlist("nomenclature[]")
    designations = request.form.getlist("designation[]")
    quantites = request.form.getlist("quantite[]")
    receptions = request.form.getlist("Réception[]")

    # Construction du form_data pour la session
    form_data = dict(request.form)
    form_data['nomenclatures'] = nomenclatures
    form_data['designations'] = designations
    form_data['quantites'] = quantites
    form_data['Réception'] = receptions

    session['last_form_data'] = form_data

    # Traitement du marché et fournisseur (commun)
    fournisseur_auto = fournisseur
    execute_uniteauto = execute_unite
    
    # Recherche du marché dans le fichier Excel en ne comparant que execute_du et execute_unite
    execute_du = execute_du.strip().upper()
    marches_xlsx['COMMANDE'] = marches_xlsx['COMMANDE'].astype(str).str.strip().str.upper()

    row_marche = marches_xlsx[(marches_xlsx['COMMANDE'] == execute_du)]

    if not row_marche.empty:
        fournisseur_auto = row_marche.iloc[0]["FOURNISSEUR"]
        execute_uniteauto = row_marche.iloc[0]["UNITE"]
    else:
        # Si le marché n'existe pas, on l'ajoute
        
        new_row = pd.DataFrame({"COMMANDE": [execute_du], "UNITE": [execute_unite], "FOURNISSEUR": [fournisseur]})
        marches_xlsx = pd.concat([marches_xlsx, new_row], ignore_index=True)
    # On peut supprimer les colonnes temporaires si besoin
    if 'execute_du' in marches_xlsx.columns:
        marches_xlsx = marches_xlsx.drop(columns=['execute_du'])

    # Sauvegarde des fichiers Excel
    try:
        marches_xlsx.to_excel(resource_path("data/marches.xlsx"), index=False)
    except Exception as e:
        print(f"Erreur lors de la sauvegarde des fichiers Excel: {e}")

    

    chapitre_roman = int_to_roman(int(chapitre)) if chapitre else ""

    # Préparation des données pour LaTeX selon le type de document
    latex_data = {
        'fournisseur': fournisseur_auto,
        'execute_du': execute_du,
        'execute_unite': execute_uniteauto,
        'date_doc': date_doc,
        'numero': numero_doc,
        'type_document': type_document,
    }

    if type_document == "doc1":
        # Document 1 : tous les champs + produits
        
        produits_xlsx['Nomenclature'] = produits_xlsx['Nomenclature'].astype(str).str.strip().str.upper()

        produits = []
        for i, nom in enumerate(nomenclatures):
            if nom.strip():
                # Normaliser la valeur recherchée
                nom_upper = str(nom).strip().upper()
                # Recherche du produit
                row = produits_xlsx[produits_xlsx["Nomenclature"] == nom_upper]

                if not row.empty:
                    designation = row.iloc[0]["Designation"]
                
                else:
                    # Choisir une désignation
                    designation = designations[i].strip() if designations[i].strip() else "Designation manuelle"
                    # Ajouter la nouvelle ligne
                    new_row = pd.DataFrame({"Nomenclature": [nom_upper], "Designation": [designation]})
                    produits_xlsx = pd.concat([produits_xlsx, new_row], ignore_index=True)
            else:
                designation = designations[i].strip() if designations[i].strip() else ""
            produits.append({
                "nomenclature": nom_upper,
                "designation": designation,
                "quantite": quantites[i]
            })

            # Sauvegarde des fichiers Excel
            try:
                produits_xlsx.to_excel(resource_path("data/produits.xlsx"), index=False)
            except Exception as e:
                print(f"Erreur lors de la sauvegarde des fichiers Excel: {e}")


        latex_data.update({
            'bon_livraison': bon_livraison,
            'date_bon_livraison': date_bon_livraison,
            'article': article,
            'chapitre': chapitre,
            'chapitre_roman': chapitre_roman,
            'nb_articles': len([n for n in nomenclatures if n.strip()]),
            'produits': produits
        })
    elif type_document == "doc2":
        # Document 2 : uniquement les champs communs
        pass  # rien à ajouter de plus
    elif type_document == "doc3":
        # Document 3 : tableau manuel (Réception)
        latex_data['receptions'] = [r for r in receptions if r.strip()]

    # Génération du PDF LaTeX
    try:
        generator = LatexGenerator()
        # Choix du template selon le type de document
        if type_document == "doc1":
            generator.template_path = resource_path("templates/latex_pv_pr_article.tex")
        elif type_document == "doc2":
            generator.template_path = resource_path("templates/latex_pv_pr_normal.tex")
        else:
            generator.template_path = resource_path("templates/latex_pv_difinitif.tex")

        pdf_path = generator.generate_document(latex_data)
        
        if pdf_path:
            # Sauvegarde du chemin du PDF dans la session
            session['pdf_path'] = pdf_path
            session['document_data'] = latex_data
            pdf_generated = True
        else:
            print("Erreur: Impossible de générer le PDF LaTeX")
            pdf_generated = False
    except Exception as e:
        print(f"Erreur lors de la génération LaTeX: {e}")
        pdf_generated = False

    # Après la génération du PDF
    session['pdf_generated'] = pdf_generated  # ou autre indicateur si besoin
    return redirect(url_for('formulaire'))

def int_to_roman(num):
    val = [
        1000, 900, 500, 400,
        100, 90, 50, 40,
        10, 9, 5, 4, 1
    ]
    syb = [
        "M", "CM", "D", "CD",
        "C", "XC", "L", "XL",
        "X", "IX", "V", "IV", "I"
    ]
    roman_num = ''
    i = 0
    while num > 0:
        for _ in range(num // val[i]):
            roman_num += syb[i]
            num -= val[i]
        i += 1
    return roman_num

def ajouter_ligne_excel(nom, designation, fichier=resource_path("data/produits.xlsx")):
    wb = load_workbook(fichier)
    ws = wb.active
    # Trouver la première ligne vide
    nouvelle_ligne = [nom, designation]
    ws.append(nouvelle_ligne)
    wb.save(fichier)

@app.route("/download_pdf")
def download_pdf():
    """Route pour télécharger le PDF généré"""
    pdf_path = session.get('pdf_path')
    if pdf_path and os.path.exists(pdf_path):
        return send_file(pdf_path, as_attachment=True, download_name=os.path.basename(pdf_path))
    else:
        return "PDF non trouvé", 404

@app.route("/view_pdf")
def view_pdf():
    """Route pour visualiser le PDF dans le navigateur"""
    pdf_path = session.get('pdf_path')
    if pdf_path and os.path.exists(pdf_path):
        return send_file(pdf_path, mimetype='application/pdf')
    else:
        return "PDF non trouvé", 404

@app.route("/save_pdf_server")
def save_pdf_server():
    """Route pour enregistrer le PDF généré dans un dossier spécifique côté serveur"""
    pdf_path = session.get('pdf_path')
    document_data = session.get('document_data')

    if pdf_path and os.path.exists(pdf_path) and document_data:
        # Récupération des données nécessaires pour le nom de fichier
        numero_doc = document_data.get('numero', 'SANS_NUMERO')
        type_document = document_data.get('type_document', '')
        execute_du = document_data.get("execute_du", "")

        # Mapping pour le segment 'change' du nom de fichier
        change_map = {
            "doc1": "prarticle",
            "doc2": "prsimple",
            "doc3": "difinitif"
        }
        change = change_map.get(type_document, "inconnu")

        # Génération des parties de date du nom de fichier
        today = datetime.now()
        date_string = today.strftime('%d_%m_%Y')
        
        # Construction du nom de fichier final en remplaçant les /
        safe_numero_doc = str(numero_doc).replace('/', '_')
        
        new_filename = f"N°{safe_numero_doc}_{change}_{execute_du}__{date_string}.pdf"

        # ✅ Dossier principal
        config = load_config()
        base_dir = config["base_dir"]
        
        # ✅ Dossier spécifique selon le type de document
        subfolder_map = {
            "doc1": "pv_prarticle",
            "doc2": "pv_prsimple",
            "doc3": "pv_difinitif"
        }
        subfolder = subfolder_map.get(type_document, "documents_autres")
        
        # ✅ Chemin final
        destination_dir = os.path.join(base_dir, subfolder)
        os.makedirs(destination_dir, exist_ok=True)
        destination_path = os.path.join(destination_dir, new_filename)
        
        try:
            shutil.copy(pdf_path, destination_path)
            print(f"✅ PDF copié dans : {destination_path}")
            session['pdf_saved_message'] = f"PDF enregistré dans : {destination_path}"
        except Exception as e:
            print(f"❌ Erreur lors de la copie : {e}")
            session['pdf_saved_message'] = f"Erreur lors de la copie : {e}"
    else:
        session['pdf_saved_message'] = "PDF non trouvé, non généré ou données de document manquantes."
    
    # On restaure les données pour réafficher le formulaire pré-rempli
    session['last_form_data'] = session.get('temp_form_data', None)
    return redirect(url_for('formulaire'))

@app.route("/api/next_numero/<type_document>")
def get_next_numero(type_document):
    config = load_config()
    base_dir = config["base_dir"]
    subfolder_map = {
        "doc1": "pv_prarticle",
        "doc2": "pv_prsimple",
        "doc3": "pv_difinitif"
    }
    subfolder = subfolder_map.get(type_document, "documents_autres")
    folder_path = os.path.join(base_dir, subfolder)

    last_number = 0
    pattern = re.compile(r"N°(\d+)_")

    if os.path.exists(folder_path):
        for filename in os.listdir(folder_path):
            print("→ fichier trouvé :", filename)  # pour débug
            match = pattern.search(filename)
            if match:
                number = int(match.group(1))
                last_number = max(last_number, number)

    suggested_numero = last_number + 1
    return jsonify({"numero": suggested_numero})

@app.route("/api/set_folder", methods=["POST"])
def set_folder():
    data = request.get_json()
    folder = data.get("folder")

    if not folder or not os.path.isdir(folder):
        return jsonify({"success": False, "message": "Dossier invalide ou inexistant."})

    config = load_config()
    config["base_dir"] = folder
    save_config(config)

    return jsonify({"success": True})


if __name__ == "__main__":
    app.run(debug=True)