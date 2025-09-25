import tkinter as tk
from tkinter import messagebox
import pathlib
import os
import subprocess
from openpyxl import Workbook, load_workbook
from PIL import Image, ImageTk
import sys
import pandas as pd

# Chemin du fichier Excel
fichier_excel = pathlib.Path("datenbank2.xlsx")
fichier_excel2 = pathlib.Path("datenbank3.xlsx")

# Récupérer le kontostand_value et les détails de la réservation à partir des arguments de la ligne de commande
kontostand_value = sys.argv[2] if len(sys.argv) > 2 else "0"
reise_details = sys.argv[1] if len(sys.argv) > 1 else "Keine Details verfügbar"

# Charger le fichier Excel
try:
    wb = load_workbook(fichier_excel)
    sheet = wb.active
except FileNotFoundError:
    messagebox.showerror("Fehler", "Datendatei nicht gefunden.")
except Exception as e:
    messagebox.showerror("Fehler", f"Ein Fehler ist aufgetreten : {e}")

try:
    wa = load_workbook(fichier_excel2)
    sheet = wa.active
except FileNotFoundError:
    messagebox.showerror("Fehler", "Datendatei nicht gefunden.")
except Exception as e:
    messagebox.showerror("Fehler", f"Ein Fehler ist aufgetreten : {e}")

# Chargement des paramètres utilisateur
def charger_utilisateur():
    try:
        df = pd.read_excel(fichier_excel)
        derniere_ligne = df.iloc[-1]
        vorname = derniere_ligne.get("Vorname", "Unbekannt")
        kontostand = derniere_ligne.get("Kontostand", 0)
        return vorname, kontostand
    except Exception as e:
        print(f"Fehler beim Laden der Datei : {e}")
        return "Unbekannt", 0

# Charger les données utilisateur
prenom_utilisateur, kontostand_value = charger_utilisateur()

# Charger les données de choix_utilisateur.xlsx
def charger_choix_utilisateur():
    try:
        df = pd.read_excel("choix_utilisateur.xlsx")
        last_choice = df.iloc[-1]  # Récupérer la dernière ligne
        return {
            "Prénom": last_choice["Prénom"],
            "Ville": last_choice["Ville"],
            "Nuits": last_choice["Nuits"],
            "Cabine": last_choice["Cabine"],
            "Prix": last_choice["Prix"],
            "Date de Départ": last_choice["Date de Départ"],
            "Date de Fin": last_choice["Date de Fin"]
        }
    except Exception as e:
        print(f"Erreur lors du chargement des choix utilisateur : {e}")
        return {}

# Utilisation de root à l'intérieur de la fonction
def create_ui():
    global adresse_entry, handynummer_entry, iban_entry, preis_entry  

    # Créer la fenêtre principale
    root = tk.Tk()
    root.title("Zahlungsinfo_seite")
    root.geometry("900x700")  
    root.configure(bg="lightblue")  


    # Cadre (Frame) pour le menu de navigation
    menu_frame = tk.Frame(root, bg="lightblue")
    menu_frame.pack(side="top", fill="x")

    # Afficher le message "Willkommen..."
    kontostand_label = tk.Label(
        menu_frame,
        text=f"Willkommen, {prenom_utilisateur} | Kontostand: {kontostand_value}€",
        font=("Arial", 12),
        bg="lightblue",
        anchor='e'
    )
    kontostand_label.pack(side="right", padx=20)

 # Ajouter des boutons "Mein Konto", "Reiseverlauf", "Abmelden" côte à côte
    btn_mein_konto = tk.Button(menu_frame, text="Mein Konto", command=mein_konto, font=("Arial", 12), bg="white")
    btn_mein_konto.pack(side="left", padx=10, pady=10)

    btn_reiseverlauf = tk.Button(menu_frame, text="Reiseverlauf", command=reiseverlauf, font=("Arial", 12), bg="white")
    btn_reiseverlauf.pack(side="left", padx=10, pady=10)

    btn_abmelden = tk.Button(menu_frame, text="Abmelden", command=abmelden, font=("Arial", 12), bg="white")
    btn_abmelden.pack(side="left", padx=10, pady=10)
    btn_retour_buchen = tk.Button(text="weiter zur Buchung", font=("Arial", 12), command=buchen, bg="lightgreen")
    btn_retour_buchen.pack(side="bottom", pady=10)
    
    # Section centrale
    main_frame = tk.Frame(root, bg="lightblue")
    main_frame.pack(fill=tk.BOTH, expand=True, padx=20, pady=10)

    # Afficher les informations de réservation
    voyage_details = reise_details.split("|")
    details_label = tk.Label(
        main_frame, 
        text=f"Reisedetails : Stadt: {voyage_details[0]}, Nacht: {voyage_details[1]}, Kabine: {voyage_details[2]}, Datum: {voyage_details[3]} à {voyage_details[4]}",
        bg="lightblue",
        font=("Arial", 14)
    )
    details_label.pack(pady=10)

    # Formulaire à gauche
    form_frame = tk.Frame(main_frame, bg="lightblue")
    form_frame.pack(side=tk.LEFT, fill=tk.Y, padx=20)

    tk.Label(form_frame, text="Kontaktdaten & Zahlungsinformationen", bg="lightblue", font=("Arial", 16, "bold")).pack(anchor=tk.W, pady=10)

    tk.Label(form_frame, text="Adresse", bg="lightblue", font=("Arial", 14)).pack(anchor=tk.W, pady=5)
    adresse_entry = tk.Entry(form_frame, width=40, font=("Arial", 12))
    adresse_entry.pack(anchor=tk.W, pady=5)

    tk.Label(form_frame, text="Handynummer", bg="lightblue", font=("Arial", 14)).pack(anchor=tk.W, pady=5)
    handynummer_entry = tk.Entry(form_frame, width=40, font=("Arial", 12))
    handynummer_entry.pack(anchor=tk.W, pady=5)

    tk.Label(form_frame, text="Zahlungsinformationen", bg="lightblue", font=("Arial", 16, "bold")).pack(anchor=tk.W, pady=20)

    tk.Label(form_frame, text="IBAN", bg="lightblue", font=("Arial", 14)).pack(anchor=tk.W, pady=5)
    iban_entry = tk.Entry(form_frame, width=40, font=("Arial", 12))
    iban_entry.pack(anchor=tk.W, pady=5)

    # Image à droite
    image_frame = tk.Frame(main_frame, bg="lightblue")
    image_frame.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True, padx=50)

    # Charger une image de plage
    try:
        image = Image.open("bilder/page7.jpeg")  
        beach_image = ImageTk.PhotoImage(image)
        image_label = tk.Label(image_frame, image=beach_image, bg="lightblue")
        image_label.image = beach_image  
        image_label.pack(fill=tk.BOTH, expand=True)
    except Exception as e:
        tk.Label(image_frame, text="Bild nicht verfügbar", bg="lightblue", font=("Arial", 14)).pack(fill=tk.BOTH, expand=True)
        print(f"Fehler beim Laden der Bild : {e}")

    root.mainloop()

# Fonctions associées aux pages
def mein_konto():
    seite1 = os.path.join(os.getcwd(), "meinkonto.py")
    subprocess.run(["python", seite1])

def reiseverlauf():
    root.destroy()
    seite2 = os.path.join(os.getcwd(), "ergebnisse.py")
    subprocess.run(["python", seite2])

def abmelden():
    if messagebox.askyesno("abmelden", "Möchten Sie sich wirklich abmelden?"):
     root.destroy()

def buchen():
    seite3 = os.path.join(os.getcwd(), "buchungsuebersicht.py")
    subprocess.run(["python", seite3])
 
create_ui()
