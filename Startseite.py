import tkinter as tk
from tkinter import ttk, messagebox
from PIL import Image, ImageTk
from openpyxl import load_workbook
import subprocess
import os
import sys
import pickle

# Chemin vers le fichier Excel contenant les données des voyages
fichier_excel = "Schiffsreisen.xlsx"

# Obtenir le prénom et le solde utilisateur passés en argument (ou valeurs par défaut)
prenom_utilisateur = sys.argv[1] if len(sys.argv) > 1 else "Unbekannte Benutzer"
kontostand_value = sys.argv[2] if len(sys.argv) > 2 else "0"

# Charger les données depuis le fichier Excel
def charger_donnees():
    voyages = []
    try:
        wb = load_workbook(fichier_excel)
        sheet = wb["Tabelle1"]  # Spécifier la feuille active par son nom exact
        
        # Lecture des données à partir de la ligne 4 (après les en-têtes)
        for row in sheet.iter_rows(min_row=4, values_only=True):
            if row[1] and row[2] and row[3] and row[4] and row[5]:  # Vérifier que toutes les colonnes importantes sont remplies
                try:
                    voyages.append({
                        "Reise": row[1],                 # Colonne B : Reisenummer
                        "Meerart": row[2],              # Colonne C : Meerart
                        "Übernachtungen": int(row[3]),  # Colonne D : Übernachtungen
                        "Städte": row[4].split(", "),   # Colonne E : besuchte Städte
                        "Schiffstyp": row[5],           # Colonne F : Schiffstyp
                    })
                except ValueError as ve:
                    print(f"debug Fehler: {row}, {ve}")  # Débogage
        return voyages
    except FileNotFoundError:
        messagebox.showerror("Fehler", "Die Datei 'Schiffsreisen.xlsx' wurde nicht gefunden.")
    except Exception as e:
        messagebox.showerror("Fehler", f"Ein Fehler beim Laden der Daten: {e}")
    return []

# Filtrer les voyages en fonction des critères sélectionnés
def filtrer_voyages():
    mer = combo_meer.get()
    nuits = combo_nuits.get()
    villes = [listbox_villes.get(i) for i in listbox_villes.curselection()]
    schiff = combo_navire.get()

    try:
        nuits = int(nuits) if nuits else None
        plage_nuits = range(max(1, nuits - 2), nuits + 3) if nuits else None

        resultats = []
        for voyage in voyages:
            if mer and voyage["Meerart"] != mer:
                continue
            if plage_nuits and voyage["Übernachtungen"] not in plage_nuits:
                continue
            if villes and not set(villes).issubset(set(voyage["Städte"])):  # Vérifier les villes
                continue
            if schiff and voyage["Schiffstyp"] != schiff:
                continue
            resultats.append(voyage)

        # Enregistrer les résultats dans un fichier temporaire
        with open('resultats_filtrés.pkl', 'wb') as f:
            pickle.dump(resultats, f)
        root.destroy()
        # Rediriger vers la page "ergebnisse.py"
        seite2 = os.path.join(os.getcwd(), "ergebnisse.py")
        subprocess.run(["python", seite2])
       

    except Exception as e:
        messagebox.showerror("Fehler", f"Ein Fehler beim Filtern: {e}")

# Fonctions associées aux pages
def mein_konto():
    seite1 = os.path.join(os.getcwd(), "meinkonto.py")
    subprocess.run(["python", seite1])

def abmelden():
    if messagebox.askyesno("abmelden", "möchten Sie sich wirklich abmelden?"):
        root.destroy()

# Initialisation de la fenêtre principale
root = tk.Tk()
root.title("Startseite")
root.geometry("800x800")
root.config(bg="lightblue")  # Fond bleu ciel

# Cadre (Frame) pour le menu de navigation
menu_frame = tk.Frame(root, bg="lightblue")
menu_frame.pack(side="top", fill="x")

# Ajouter des boutons "Mein Konto", "Reiseverlauf", "Abmelden" côte à côte
btn_mein_konto = tk.Button(menu_frame, text="Mein Konto", command=mein_konto, font=("Arial", 12), bg="white")
btn_mein_konto.pack(side="left", padx=10, pady=10)

btn_abmelden = tk.Button(menu_frame, text="Abmelden", command=abmelden, font=("Arial", 12), bg="white")
btn_abmelden.pack(side="left", padx=10, pady=10)

# Label pour le Kontostand (solde du compte) et le nom d'utilisateur
kontostand_label = tk.Label(
    menu_frame,
    text=f"Willkommen, {prenom_utilisateur} | Kontostand: {kontostand_value}€",
    font=("Arial", 10),
    bg="lightblue",
    anchor='e'
)
kontostand_label.pack(side="right", padx=10, pady=10)

# Charger les données des voyages
voyages = charger_donnees()

# Options de sélection
options = {
    "Meerart": list(set(v["Meerart"] for v in voyages)),
    "Anzahl Übernachtungen": [str(i) for i in range(1, 26)],  # De 1 à 25
    "Schiffstyp": list(set(v["Schiffstyp"] for v in voyages)),
}

# Cadre principal pour les éléments à gauche (formulaire) et à droite (image)
main_frame = tk.Frame(root, bg="lightblue")
main_frame.pack(expand=True, fill="both")

# Cadre pour le formulaire
form_frame = tk.Frame(main_frame, bg="lightblue")
form_frame.pack(side="left", expand=True, fill="both", padx=10, pady=10)

# Titre du formulaire
form_title = tk.Label(form_frame, text="Schiffsreise Auswahl", font=("Arial", 16, "bold"), bg="lightblue")
form_title.pack(pady=10)

# Sélection de la mer
tk.Label(form_frame, text="Meerart", bg="lightblue").pack(pady=(10, 0))
combo_meer = ttk.Combobox(form_frame, values=options["Meerart"])
combo_meer.pack(pady=5)

# Sélection de la durée
tk.Label(form_frame, text="Anzahl Übernachtungen", bg="lightblue").pack(pady=(10, 0))
combo_nuits = ttk.Combobox(form_frame, values=options["Anzahl Übernachtungen"])
combo_nuits.pack(pady=5)

# Sélection du type de navire
tk.Label(form_frame, text="Schiffstyp", bg="lightblue").pack(pady=(10, 0))
combo_navire = ttk.Combobox(form_frame, values=options["Schiffstyp"])
combo_navire.pack(pady=5)

# Cadre pour la sélection des villes
frame_villes = tk.LabelFrame(form_frame, text="Besuchte Städte", bg="lightblue")
frame_villes.pack(pady=10)

# Création d'une Scrollbar et d'une Listbox pour les villes
scrollbar = tk.Scrollbar(frame_villes, orient=tk.VERTICAL)
listbox_villes = tk.Listbox(frame_villes, selectmode=tk.MULTIPLE, yscrollcommand=scrollbar.set, bg="white")
scrollbar.config(command=listbox_villes.yview)

# Ajouter les villes à la Listbox
for ville in sorted({ville for v in voyages for ville in v["Städte"]}):  # Créer une liste unique et triée
    listbox_villes.insert(tk.END, ville)

# Placement des widgets
listbox_villes.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

# Bouton "Filtern"
btn_filtern = tk.Button(form_frame, text="Filtern", font=("Arial", 12), command=filtrer_voyages, bg="lightgreen")
btn_filtern.pack(pady=10)  # Plus proche du centre au lieu de "side='bottom'"

# Cadre pour l'image à droite
image_frame = tk.Frame(main_frame, bg="lightblue")
image_frame.pack(side="right", expand=True, fill="both", padx=10)

# Charger et afficher l'image
try:
    image = Image.open("bilder/img_startseite.jpg")  # Remplacez par le chemin de votre image
    image = image.resize((300, 400))  # Ajustez la taille de l'image
    photo = ImageTk.PhotoImage(image)
    image_label = tk.Label(image_frame, image=photo)
    image_label.image = photo  # Garder une référence à l'image
    image_label.pack(expand=True, fill="both")
except Exception as e:
    print("Fehler beim laden der Bild :", e)

# Lancer la boucle principale Tkinter
root.mainloop()
