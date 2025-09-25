import tkinter as tk
from tkinter import messagebox
from openpyxl import load_workbook
from PIL import Image, ImageTk
import os
import subprocess

# Chemin du fichier Excel contenant les utilisateurs
fichier_excel = "datenbank2.xlsx"

# Fonction pour récupérer les données du dernier utilisateur enregistré
def obtenir_dernier_utilisateur():
    try:
        wb = load_workbook(fichier_excel)
        sheet = wb.active

        # Trouver la dernière ligne contenant des données
        max_row = sheet.max_row
        if max_row >= 2:  # S'assurer qu'il y a des utilisateurs enregistrés
            vorname = sheet.cell(row=max_row, column=1).value
            nachname = sheet.cell(row=max_row, column=2).value
            password = sheet.cell(row=max_row, column=3).value
            kontostand = sheet.cell(row=max_row, column=4).value
            return vorname, nachname, password, kontostand
        else:
            return "Inconnu", "Inconnu", 0
    except Exception as e:
        print(f"Fehler beim Laden der Excel Datei : {e}")
        return "Fehler", "Fehler", 0

# Fonctions des boutons

def mein_konto():
    messagebox.showinfo("Mein Konto", "Sie sind schon in der Seite 'Mein Konto'.")


def abmelden():
    # Fermer l'application
    if messagebox.askyesno("Abmelden", "Wollen Sie sich wirklich abmelden ?"):
        root.destroy()

# Récupérer les données du dernier utilisateur enregistré
vorname, nachname, password, kontostand = obtenir_dernier_utilisateur()

# Initialisation de la fenêtre principale
root = tk.Tk()
root.title("Mein Konto")
root.geometry("800x650")
root.config(bg="lightblue")

# Cadre pour le menu de navigation
menu_frame = tk.Frame(root, bg="lightblue")
menu_frame.pack(side="top", fill="x")

# Ajouter des boutons au menu

btn_mein_konto = tk.Button(menu_frame, text="Mein Konto", command=mein_konto, font=("Arial", 12, "bold"), bg="green", fg="white")
btn_mein_konto.pack(side="left", padx=10, pady=10)


btn_abmelden = tk.Button(menu_frame, text="Abmelden", command=abmelden, font=("Arial", 12), bg="white")
btn_abmelden.pack(side="left", padx=10, pady=10)

# Afficher le solde actuel
kontostand_label = tk.Label(menu_frame, text=f"Kontostand: {kontostand}€", font=("Arial", 12, "bold"), bg="lightblue")
kontostand_label.pack(side="right", padx=10, pady=10)

# Cadre principal pour les informations utilisateur et l'image
content_frame = tk.Frame(root, bg="lightblue")
content_frame.pack(expand=True, fill="both", padx=10, pady=10)

# Cadre pour afficher les informations utilisateur
form_frame = tk.Frame(content_frame, bg="lightblue")
form_frame.pack(side="left", expand=True, fill="both", padx=10, pady=10)

# Titre du formulaire
form_title = tk.Label(form_frame, text="Persönliche Informationen", font=("Arial", 16, "bold"), bg="lightblue")
form_title.pack(pady=10)

# Informations utilisateur
label_vorname = tk.Label(form_frame, text=f"Vorname: {vorname}", font=("Arial", 12), bg="lightblue")
label_vorname.pack(anchor="w", padx=20, pady=5)

label_nachname = tk.Label(form_frame, text=f"Nachname: {nachname}", font=("Arial", 12), bg="lightblue")
label_nachname.pack(anchor="w", padx=20, pady=5)


label_password = tk.Label(form_frame, text=f"Password: {password}", font=("Arial", 12), bg="lightblue")
label_password.pack(anchor="w", padx=20, pady=5)


label_kontostand = tk.Label(form_frame, text=f"Kontostand: {kontostand}€", font=("Arial", 12), bg="lightblue")
label_kontostand.pack(anchor="w", padx=20, pady=5)

# Cadre pour afficher l'image
image_frame = tk.Frame(content_frame, bg="lightblue")
image_frame.pack(side="right", fill="y", padx=20)

# Chargement de l'image
try:
    avatar_image = Image.open("bilder/avatar2.png").resize((150, 150))  # Redimensionner l'image
    avatar_photo = ImageTk.PhotoImage(avatar_image)
    avatar_label = tk.Label(image_frame, image=avatar_photo, bg="lightblue")
    avatar_label.pack(pady=20)
except Exception as e:
    print(f"Fehler beim laden der Bild : {e}")
    tk.Label(image_frame, text="Bild nicht verfügbar", bg="lightblue", fg="red", font=("Arial", 12)).pack(pady=20)

# Lancer la boucle principale Tkinter
root.mainloop()
