import tkinter as tk
from tkinter import ttk
from PIL import Image, ImageTk, ImageOps
from tkinter import messagebox
from tkcalendar import DateEntry, Calendar
from openpyxl import load_workbook, Workbook
import pandas as pd
import random
import os
import sys
import subprocess
import datetime

# Charger les données depuis datenbank2.xlsx et récupérer la dernière ligne
def charger_derniere_ligne():
    try:
        fichier_excel = "datenbank2.xlsx"
        df = pd.read_excel(fichier_excel)
        derniere_ligne = df.iloc[-1]
        vorname = derniere_ligne["Vorname"]
        kontostand = derniere_ligne["Kontostand"]
        return vorname, kontostand
    except Exception as e:
        print(f"Fehler beim Laden der Excel Datei : {e}")
        return "Unbekannt", 0

def save_user_choice(first_name, selected_city, selected_nights, selected_cabin, start_date, end_date, cabin_price):
    # Nom du fichier où les choix seront sauvegardés
    choix_fichier = "choix_utilisateur.xlsx"

    try:
        # Charger ou créer le fichier Excel
        if os.path.exists(choix_fichier):
            wb = load_workbook(choix_fichier)
        else:
            wb = Workbook()
        
        # Toujours obtenir la feuille active ou créer une nouvelle si nécessaire
        sheet = wb.active
        
        # Si c'est un nouveau fichier, ajoutez les en-têtes
        if sheet.max_row == 1:  # Vérifie si c'est la première ligne (juste après la création)
            sheet.append(["vorname", "stadt", "anzahl übernachtung", "kabine", "Preis", "start datum", "end datum"])

        # Ajouter les choix de l'utilisateur
        sheet.append([first_name, selected_city, selected_nights, selected_cabin, cabin_price, start_date, end_date])
        wb.save(choix_fichier)
    except Exception as e:
        print(f"Fehler beim speichern der Daten : {e}")
        
# Récupérer les détails du voyage passés en argument
reise_details = sys.argv[1] if len(sys.argv) > 1 else "Keine Details verfügbar"
reise_labels = ["Reisenummer:", "Meerart:", "Übernachtungen:", "B. Städte:", "Schiffstyp:"]
reise_info = reise_details.split("|")
reise_anzeige = " | ".join([f"{label} {value}" for label, value in zip(reise_labels, reise_info)])

# Récupérer le prénom et le solde
vorname, kontostand_value = charger_derniere_ligne()

# Extraire les informations sur les villes et les nuits
visited_cities = reise_info[3].split(",")  # Liste des villes
max_nuits = int(reise_info[2])  # Nombre maximal de nuits

# Fonction pour obtenir les dates valides en fonction du type de navire
def get_valid_start_dates(ship_type):
    start_date = datetime.date(2025, 5, 1)
    end_date = datetime.date(2025, 10, 31)
    
    valid_dates = []
    
    current_date = start_date
    while current_date <= end_date:
        if ship_type == "A" and current_date.weekday() == 0:  # Lundi
            valid_dates.append(current_date)
        elif ship_type == "B" and current_date.weekday() == 1:  # Mardi
            valid_dates.append(current_date)
        elif ship_type == "C" and current_date.weekday() == 2:  # Mercredi
            valid_dates.append(current_date)
        elif ship_type == "D" and current_date.weekday() == 3:  # Jeudi
            valid_dates.append(current_date)
        elif ship_type == "E" and current_date.weekday() == 4:  # Vendredi
            valid_dates.append(current_date)
        elif ship_type == "F" and current_date.weekday() == 5:  # Samedi
            valid_dates.append(current_date)
        elif ship_type in ["G", "H", "I"] and current_date.weekday() == 6:  # Dimanche
            valid_dates.append(current_date)
        elif ship_type == "J" and current_date.weekday() == 0 and current_date.day <= 7:  # Premier lundi
            valid_dates.append(current_date)
        elif ship_type == "K" and current_date.weekday() == 2 and current_date.day <= 7:  # Premier mercredi
            valid_dates.append(current_date)
        elif ship_type == "X" and current_date.day == 1:  # Premier jour du mois
            valid_dates.append(current_date)
        
        current_date += datetime.timedelta(days=1)
    
    return valid_dates

# Fenêtre principale
root = tk.Tk()
root.title("Kabinenart_seite")
root.geometry("1000x800")
root.config(bg="#d0e6f5")

# Fonctions associées aux pages
def mein_konto():
    seite1 = os.path.join(os.getcwd(), "meinkonto.py")
    subprocess.run(["python", seite1])


def abmelden():
    if messagebox.askyesno("Abmelden", "Möchten Sie sich wirklich abmelden?"):
        root.destroy()

def retour_reiseverlauf():
    # Fermer la fenêtre actuelle (ergebnisse.py)
    root.destroy()
    
    # Lancer Startseite.py
    seite1 = os.path.join(os.getcwd(), "ergebnisse.py")
    subprocess.run(["python", seite1])



def weiter_zahlunginfo():
    # Récupérer les choix de l'utilisateur
    selected_city = ville_combobox.get()
    selected_nights = nuit_combobox.get()
    selected_cabin_value = selected_cabin.get()
    start_date = start_date_entry.get()
    end_date = end_date_entry.get()

    # Obtenir le prix de la cabine sélectionnée
    selected_cabin_price = cabins_dict.get(selected_cabin_value, 0)

    # Valider les choix
    if not all([selected_city, selected_nights, selected_cabin_value, start_date, end_date]):
        messagebox.showerror("fehler", "füllen Sie zuerst alle felder aus")
        return

    # Enregistrez les choix avec le prix inclus
    save_user_choice(vorname, selected_city, selected_nights, selected_cabin_value, start_date, end_date, selected_cabin_price)

    # Fermer la fenêtre actuelle
    root.destroy()

    # Lancer la page de paiement tout en passant les détails de la réservation
    details = f"{selected_city}|{selected_nights}|{selected_cabin_value}|{start_date}|{end_date}"
    seite1 = os.path.join(os.getcwd(), "zahlungsinfo.py")
    subprocess.run(["python", seite1, details])
# En-tête
header_frame = tk.Frame(root, bg="#d0e6f5")
header_frame.pack(fill="x", padx=10, pady=10)

# Menu de navigation
menu_frame = tk.Frame(root, bg="lightblue")
menu_frame.pack(side="top", fill="x")

btn_mein_konto = tk.Button(menu_frame, text="Mein Konto", command=mein_konto, font=("Arial", 12), bg="white")
btn_mein_konto.pack(side="left", padx=10, pady=10)


btn_abmelden = tk.Button(menu_frame, text="Abmelden", command=abmelden, font=("Arial", 12), bg="white")
btn_abmelden.pack(side="left", padx=10, pady=10)

# Afficher le prénom et le solde
kontostand_label = tk.Label(
    header_frame, 
    text=f" {vorname} | Kontostand: {kontostand_value}€", 
    font=("Arial", 12),
    bg="lightblue",
    anchor="e"
)
kontostand_label.pack(side="right", padx=10)

# Titre principal
title_label = tk.Label(root, text="Kabinenart auswählen und Reise buchen", font=("Arial", 18, "bold"), bg="#d0e6f5")
title_label.pack(pady=20)

# Informations sur le voyage
details_frame = tk.Frame(root, bg="#d0e6f5")
details_frame.pack(pady=10)

det_label = tk.Label(details_frame, text=reise_anzeige, font=("Arial", 12), bg="#d0e6f5")
det_label.pack()

# Création de la partie scrollable
canvas = tk.Canvas(root, bg="#d0e6f5")
scrollbar = tk.Scrollbar(root, orient="vertical", command=canvas.yview)
scrollable_frame = tk.Frame(canvas, bg="#d0e6f5")

scrollable_frame.bind(
    "<Configure>",
    lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
)

canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
canvas.configure(yscrollcommand=scrollbar.set)

scrollbar.pack(side="right", fill="y")
canvas.pack(side="left", fill="both", expand=True)

# Section pour choisir la ville et le nombre de nuits
selection_frame = tk.Frame(scrollable_frame, bg="#d0e6f5")
selection_frame.pack(pady=20)

# Sélectionner la ville parmi les villes visitées
tk.Label(selection_frame, text="Besuchte Städte", font=("Arial", 14), bg="#d0e6f5").grid(row=0, column=0, padx=10, pady=10)
ville_combobox = ttk.Combobox(selection_frame, values=visited_cities, font=("Arial", 12), state="readonly")
ville_combobox.grid(row=0, column=1, padx=10, pady=10)

# Sélectionner le nombre de nuits (1 à max_nuits)
tk.Label(selection_frame, text="Anzahl Übernachtung", font=("Arial", 14), bg="#d0e6f5").grid(row=1, column=0, padx=10, pady=10)
nuit_combobox = ttk.Combobox(selection_frame, values=list(range(1, max_nuits + 1)), font=("Arial", 12), state="readonly")
nuit_combobox.grid(row=1, column=1, padx=10, pady=10)

# Section des cabines
cabin_frame = tk.Frame(scrollable_frame, bg="#d0e6f5")
cabin_frame.pack(pady=20)

for i in range(3):
    cabin_frame.grid_columnconfigure(i, weight=1)

cabins = [
    ("Innenkabine", 1000, "Kabinentypen/Aussenkabine.JPG"),
    ("Außenkabine", 3000, "Kabinentypen/Balkonkabine.JPG"),
    ("Balkonkabine", 5000, "Kabinentypen/Innenkabine.JPG"),
    ("Luxuskabine 1", 10000, "Kabinentypen/Luxuskabine Kategorie 1.JPG"),
    ("Luxuskabine 2", 15000, "Kabinentypen/Luxuskabine Kategorie 2.JPG"),
    ("Luxuskabine 3", 20000, "Kabinentypen/Luxuskabine Kategorie 3.JPG"),
]

# Dictionnaire des cabines et de leurs prix
cabins_dict = {name: price for name, price, _ in cabins}

# Création d'une variable pour le choix de la cabine
selected_cabin = tk.StringVar(value="")  # Variable pour stocker la cabine sélectionnée

# Création de boutons radio pour chaque cabine
for j in range(2):
    for i in range(3):
        index = j * 3 + i
        if index < len(cabins):
            cabin_name, price, image_path = cabins[index]
            cabin_inner_frame = tk.Frame(cabin_frame, bg="#d0e6f5", highlightbackground="black", highlightthickness=1)
            cabin_inner_frame.grid(row=j, column=i, padx=10, pady=10, sticky="nsew")

            tk.Label(cabin_inner_frame, text=f"{cabin_name} ({price}€)", font=("Arial", 14, "bold"), bg="#d0e6f5", fg="red").pack(pady=5)

            try:
                img = Image.open(image_path)
                img = img.resize((200, 150), Image.Resampling.LANCZOS)
                if kontostand_value >= price:
                    photo = ImageTk.PhotoImage(img)
                    enabled = True
                else:
                    gray_img = ImageOps.grayscale(img)
                    gray_img = gray_img.convert("RGB")
                    photo = ImageTk.PhotoImage(gray_img)
                    enabled = False

            except Exception as e:
                print(f"Fehler beim Laden der Bild : {e}")
                photo = None
                enabled = False

            img_label = tk.Label(cabin_inner_frame, image=photo, bg="#d0e6f5")
            img_label.image = photo
            img_label.pack()

            # Création d'un bouton radio pour chaque cabine
            if enabled:
                radiobutton = tk.Radiobutton(
                    cabin_inner_frame,
                    text="auswählen",
                    variable=selected_cabin,
                    value=cabin_name,
                    bg="#d0e6f5",
                    font=("Arial", 12)
                )
                radiobutton.pack(pady=10)

# Sélection des dates
date_frame = tk.Frame(scrollable_frame, bg="#d0e6f5")
date_frame.pack(pady=20)

tk.Label(date_frame, text="Reisezeitraum auswählen:", font=("Arial", 14), bg="#d0e6f5").grid(row=0, column=0, columnspan=2, pady=10)

tk.Label(date_frame, text="Startdatum:", font=("Arial", 12), bg="#d0e6f5").grid(row=1, column=0, padx=10, sticky="w")
start_date_entry = DateEntry(date_frame, font=("Arial", 12), width=15, date_pattern="dd-mm-yyyy", 
                              mindate=datetime.date(2025, 5, 1), maxdate=datetime.date(2025, 10, 31))
start_date_entry.grid(row=1, column=1, padx=10, sticky="w")

tk.Label(date_frame, text="Enddatum:", font=("Arial", 12), bg="#d0e6f5").grid(row=2, column=0, padx=10, sticky="w")
end_date_entry = DateEntry(date_frame, font=("Arial", 12), width=15, date_pattern="dd-mm-yyyy", 
                            mindate=datetime.date(2025, 5, 1), maxdate=datetime.date(2025, 10, 31))
end_date_entry.grid(row=2, column=1, padx=10, sticky="w")

# Boutons de navigation
button_frame = tk.Frame(scrollable_frame, bg="#d0e6f5")
button_frame.pack(pady=20)

btn_retour_startseite = tk.Button(button_frame, text="Zurück zur reiseverlauf", font=("Arial", 12), command=retour_reiseverlauf, bg="lightgreen")
btn_retour_startseite.pack(side="left", padx=10, pady=10)

btn_weiter_kabinenart = tk.Button(button_frame, text="Weiter zur Bezahlung", font=("Arial", 12), command=weiter_zahlunginfo, bg="lightgreen")
btn_weiter_kabinenart.pack(side="right", padx=10, pady=10)

root.mainloop()
