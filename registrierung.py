import os
import tkinter as tk
from tkinter import messagebox
from openpyxl import Workbook, load_workbook
import pathlib
from PIL import Image, ImageTk

# Chemin du fichier Excel
fichier_excel = pathlib.Path("datenbank2.xlsx")

# Vérifier si le fichier existe, sinon le créer avec les en-têtes
if not fichier_excel.exists():
    wb = Workbook()
    sheet = wb.active
    sheet["A1"] = "Vorname"
    sheet["B1"] = "Nachname"
    sheet["C1"] = "Password"
    sheet["D1"] = "Kontostand"
    wb.save(fichier_excel)

# Fonction pour enregistrer les données dans le fichier Excel
def enregistrer_donnees():
    vorname = username_entry.get().strip()
    nachname = nachname_entry.get().strip()
    password = password_entry.get().strip()
    kontostand = 0


    if not vorname or not nachname or not password:
        messagebox.showerror("Fehler", "alle Felder müssen ausgefüllt werden.")
        return

    # Charger le fichier Excel existant
    wb = load_workbook(fichier_excel)
    sheet = wb.active

    # Vérifier si les données existent déjà
    for row in sheet.iter_rows(min_row=2, max_row=sheet.max_row, values_only=True):
        if row[0] == vorname and row[1] == nachname:
            messagebox.showerror("Fehler", "Diese Benutzer existiert schon")
            return

    # Ajouter les données dans une nouvelle ligne
    nouvelle_ligne = sheet.max_row + 1
    sheet.cell(row=nouvelle_ligne, column=1, value=vorname)
    sheet.cell(row=nouvelle_ligne, column=2, value=nachname)
    sheet.cell(row=nouvelle_ligne, column=3, value=password)
    sheet.cell(row=nouvelle_ligne, column=4, value=kontostand)
    

    # Enregistrer le fichier Excel
    wb.save(fichier_excel)

    # Message de confirmation
    messagebox.showinfo("Erfolgreich", "Daten erfolgreich gespeichert")

    # Réinitialiser les champs de saisie
    username_entry.delete(0, tk.END)
    nachname_entry.delete(0, tk.END)
    password_entry.delete(0, tk.END)


# Fonction pour fermer la fenêtre
def fermer_fenetre():
    window.destroy()

# Fonction pour revenir à la page d'inscription
def zurruck_anmeldung():
    window.destroy()  # Fermer la fenêtre actuelle
    os.system("python anmeldung.py")  # Lancer le script anmeldung.py


# Création de la fenêtre principale
window = tk.Tk()
window.title("Registrierungseite")
window.geometry("800x600")
window.config(background='lightblue')

# Création du formulaire
form_frame = tk.Frame(window, bg='lightblue', padx=20, pady=20)
form_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

# Titre
label_title = tk.Label(form_frame, text="REGISTRIERUNG SEITE", font=("Arial", 16, "bold"), bg='lightblue')
label_title.pack(pady=20)

# Séparateur
separator = tk.Frame(form_frame, height=2, bg='lightblue')
separator.pack(fill=tk.X, pady=10)

# Champ Vorname
username_frame = tk.Frame(form_frame, bg='lightblue')
username_frame.pack(fill=tk.X, pady=5)
label_username = tk.Label(username_frame, text="Vorname:", font=("Arial", 12), bg='lightblue')
label_username.pack(side=tk.LEFT, anchor=tk.W)
username_entry = tk.Entry(username_frame, font=("Arial", 12), bg='white', width=25)
username_entry.pack(side=tk.RIGHT, fill=tk.X, expand=True)

# Champ Nachname
nachname_frame = tk.Frame(form_frame, bg='lightblue')
nachname_frame.pack(fill=tk.X, pady=5)
label_nachname = tk.Label(nachname_frame, text="Nachname:", font=("Arial", 12), bg='lightblue')
label_nachname.pack(side=tk.LEFT, anchor=tk.W)
nachname_entry = tk.Entry(nachname_frame, font=("Arial", 12), bg='white', width=25)
nachname_entry.pack(side=tk.RIGHT, fill=tk.X, expand=True)

# Champ Passwort
password_frame = tk.Frame(form_frame, bg='lightblue')
password_frame.pack(fill=tk.X, pady=5)
label_password = tk.Label(password_frame, text="Password:", font=("Arial", 12), bg='lightblue')
label_password.pack(side=tk.LEFT, anchor=tk.W)
password_entry = tk.Entry(password_frame, show='*', font=("Arial", 12), bg='white', width=25)
password_entry.pack(side=tk.RIGHT, fill=tk.X, expand=True)

def fermer_fenetre():
     if messagebox.askyesno("abbrechen", "möchten Sie sich wirklich abmelden?"):
        window.destroy()

# Boutons
button_frame = tk.Frame(form_frame, bg='lightblue')
button_frame.pack(pady=25)

# Bouton pour enregistrer les données
btn_enregistrer = tk.Button(button_frame, text="Registrieren", command=enregistrer_donnees, font=("Arial", 12), bg='green', fg='white')
btn_enregistrer.pack(side=tk.LEFT, fill=tk.X, expand=True)

# Bouton pour fermer la fenêtre
btn_annuler = tk.Button(button_frame, text="Abbrechen", command=fermer_fenetre, font=("Arial", 12), bg='red', fg='white')
btn_annuler.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(10, 0))

# Bouton pour revenir à l'écran d'inscription
btn_anmeldung = tk.Button(button_frame, text="Anmeldung", command=zurruck_anmeldung, font=("Arial", 12), bg='white')
btn_anmeldung.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(20, 10))

# Image (optionnelle)
image_frame = tk.Frame(window, bg="lightblue")
image_frame.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True)

try:
    image = Image.open("bilder/bild3.jpeg")  # Remplacez par le chemin de votre image
    image = image.resize((350, 500))  # Ajustez la taille de l'image
    photo = ImageTk.PhotoImage(image)
    image_label = tk.Label(image_frame, image=photo, bg="lightblue")
    image_label.image = photo  # Garder une référence à l'image
    image_label.pack(expand=True, fill="both")
except Exception as e:
    image_label = tk.Label(image_frame, text="Bild nicht verfügbar", font=("Arial", 12), bg="lightblue", fg="red")
    image_label.pack(expand=True, fill="both")

# Lancer l'application
window.mainloop()
