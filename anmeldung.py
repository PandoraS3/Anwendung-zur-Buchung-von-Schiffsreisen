import os
from openpyxl import load_workbook, Workbook
import tkinter as tk
from tkinter import messagebox
from PIL import Image, ImageTk
import random

# Chemin vers le fichier Excel
fichier_excel = "datenbank2.xlsx"

# Fonction de connexion
def login():
    identifiant = entry_id.get().strip()
    password = entry_password.get().strip()

    if not identifiant or not password:
        lbl_connexion.config(text="Bitte geben Sie Ihre Benutzername und Password", bg="lightblue")
        messagebox.showwarning("Anmeldeseite", "Die Felder müssen ausgefüllt werden.")
        return

    try:
        # Charger le fichier Excel
        wb = load_workbook(fichier_excel)
        sheet = wb.active

        # Vérifier si les identifiants existent
        for row_index, row in enumerate(sheet.iter_rows(min_row=2, max_row=sheet.max_row, values_only=False)): # Utilisez 'False' pour obtenir des objets Cell
            if row[0].value == identifiant and row[2].value == password:  # Correspondance prénom (col A) et mot de passe (col C)
                lbl_connexion.config(text="Willkommen", bg="green")
                messagebox.showinfo("Erfolgreiche Anmeldung", "Willkommen, " + identifiant + "!")
                
                # Récupérer le kontostand (dans la 4ème colonne)
                kontostand_cell = row[3]  # Ceci est une cellule, pas une valeur
                kontostand_value = kontostand_cell.value
                
                try:
                    kontostand = int(kontostand_value) if kontostand_value is not None else 0
                except ValueError:
                    messagebox.showerror("Fehler", "Der Kontostand ist kein gültiger Betrag.")
                    return
                
                # Ajouter un bonus aléatoire au kontostand
                bonus = random.randint(1000, 3000)
                kontostand += bonus
                if kontostand > 20000:
                    kontostand = 20000  # Plafonner le kontostand à 20.000€
                
                # Mettre à jour la valeur dans la cellule
                kontostand_cell.value = kontostand 
                wb.save(fichier_excel)  # Enregistrer les modifications

                messagebox.showinfo("Bonus erhalten!", f"Sie haben einen Bonus von {bonus}€ erhalten! Ihr aktueller Kontostand beträgt {kontostand}€.")

                # Rediriger vers Startseite.py
                root.destroy()  # Fermer la fenêtre actuelle
                os.system(f"python Startseite.py {identifiant} {kontostand}")  # Lancer le script Startseite.py
                return

        # Si aucun résultat trouvé
        lbl_connexion.config(text="Ungültig", bg="red")
        messagebox.showerror("Anmeldeseite", "Falscher Benutzername oder falsches Passwort.")
    except FileNotFoundError:
        messagebox.showerror("Fehler", "Datendatei nicht gefunden.")
    except Exception as e:
        messagebox.showerror("Fehler", f"Ein Fehler ist aufgetreten : {e}")

# Fonction pour quitter l'application
# Fermer l'application
def abmelden():
    if messagebox.askyesno("Abmelden", "Möchten Sie sich wirklich abmelden?"):
        root.destroy()

# Fonction pour ouvrir la page d'enregistrement
def register():
    root.destroy()  # Fermer la fenêtre actuelle
    os.system("python registrierung.py")  # Lancer le script registrierung.py

# Initialisation de la fenêtre principale
root = tk.Tk()
root.title("Anmeldung_seite")
root.geometry("800x600")
root.config(bg="lightblue")

# Cadre principal
main_frame = tk.Frame(root, bg="lightblue")
main_frame.pack(expand=True, fill="both")

# Cadre pour le formulaire
form_frame = tk.Frame(main_frame, bg="lightblue", padx=20, pady=20)
form_frame.pack(side="left", expand=True, fill="both", padx=10, pady=10)

# Titre du formulaire
form_title = tk.Label(form_frame, text="ANMELDE SEITE", font=("Arial", 16, "bold"), bg="lightblue")
form_title.pack(pady=20)

# Champ d'identifiant
lbl_id = tk.Label(form_frame, text="Benutzername", font=("Arial", 12), bg="lightblue")
lbl_id.pack(pady=5)
entry_id = tk.Entry(form_frame, font=("Arial", 12))
entry_id.pack(fill=tk.X, pady=5)

# Champ de mot de passe
lbl_password = tk.Label(form_frame, text="Password", font=("Arial", 12), bg="lightblue")
lbl_password.pack(pady=5)
entry_password = tk.Entry(form_frame, font=("Arial", 12), show="*")
entry_password.pack(fill=tk.X, pady=5)

# Étiquette pour les messages de connexion
lbl_connexion = tk.Label(form_frame, text="", font=("Arial", 12), bg="lightblue", fg="black")
lbl_connexion.pack(pady=10)

# Boutons d'action
bouton_frame = tk.Frame(form_frame, bg="lightblue")
bouton_frame.pack(fill=tk.X, pady=10)

btn_login = tk.Button(bouton_frame, text="Anmelden", command=login, font=("Arial", 12), bg="white")
btn_login.pack(side="left", padx=10)

btn_cancel = tk.Button(bouton_frame, text="Abbrechen", command=abmelden, font=("Arial", 12), bg="white")
btn_cancel.pack(side="left", padx=10)

# Section pour s'inscrire
konto_frame = tk.Frame(form_frame, bg="lightblue")
konto_frame.pack(fill=tk.X, pady=10)

lbl_konto = tk.Label(konto_frame, text="Noch kein Konto?", font=("Arial", 10), bg="lightblue")
lbl_konto.pack(side="left", padx=5)

btn_register = tk.Button(konto_frame, text="Registrierung", command=register, font=("Arial", 12), bg="white")
btn_register.pack(side="left", padx=5)

# Cadre pour l'image
image_frame = tk.Frame(main_frame, bg="lightblue")
image_frame.pack(side="right", expand=True, fill="both")

# Charger et afficher l'image
try:
    image = Image.open("bilder/bild2.jpeg")  # Remplacez par le chemin de votre image
    image = image.resize((300, 500))  # Ajustez la taille de l'image
    photo = ImageTk.PhotoImage(image)
    image_label = tk.Label(image_frame, image=photo, bg="lightblue")
    image_label.image = photo  # Garder une référence à l'image
    image_label.pack(expand=True, fill="both")
except Exception as e:
    image_label = tk.Label(image_frame, text="Bild nicht verfügbar", font=("Arial", 12), bg="lightblue", fg="red")
    image_label.pack(expand=True, fill="both")

# Lancer la boucle principale Tkinter
root.mainloop()
