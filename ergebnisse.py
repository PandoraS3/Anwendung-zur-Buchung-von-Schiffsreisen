import tkinter as tk
from tkinter import ttk, messagebox
import pickle
import subprocess
import os
import sys
import pandas as pd  # Ajouter l'importation de pandas pour lire le fichier Excel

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
        print(f"Erreur lors du chargement des données Excel : {e}")
        return "Unbekannt", 0

# Charger les résultats filtrés depuis le fichier pickle
def charger_resultats_filtrés():
    try:
        with open('resultats_filtrés.pkl', 'rb') as f:
            return pickle.load(f)
    except FileNotFoundError:
        messagebox.showerror("Fehler", "Gefilterte Ergebnisse wurden nicht gefunden.")
        return []
    except Exception as e:
        messagebox.showerror("Fehler", f"Fehler beim Laden von gefilterten Ergebnissen : {e}")
        return []

# Fonction pour revenir à la page Startseite
def retour_startseite():
    messagebox.showwarning("Achtung", "Sie werden Sie sich neu anmelden")
    if messagebox.askyesno("weiter zur Anmeldung Seite", "möchten Sie der Seite verlassen?"):
     # Lancer Startseite.py
      seite1 = os.path.join(os.getcwd(), "anmeldung.py")
      root.destroy()
    subprocess.run(["python", seite1])
    
    
    
    

# Fonction pour aller à la page kabinenart.py
def weiter_kabinenart():
    # Récupérer les informations de la ligne sélectionnée
    selected_item = treeview.focus()
    if not selected_item:
        messagebox.showwarning("Achtung", "Bitte wählen Sie eine Reise aus, um fortzufahren.")
        return
    
    details = treeview.item(selected_item, "values")
    reise_details = "|".join(details)  # Concaténer les détails en une seule chaîne séparée par "|"

    # Fermer la fenêtre actuelle
    root.destroy()

    # Lancer kabinenart.py en passant les détails du voyage comme argument
    seite3 = os.path.join(os.getcwd(), "kabinenart.py")
    subprocess.run(["python", seite3, reise_details])

# Fonctions associées aux pages
def mein_konto():
    seite1 = os.path.join(os.getcwd(), "meinkonto.py")
    subprocess.run(["python", seite1])

def reiseverlauf():
    messagebox.showinfo("Reiseverlauf", "Sie sind schon in der Seite 'Reiseverlauf'.")

def abmelden():
    if messagebox.askyesno("abmelden", "möchten Sie sich wirklich abmelden?"):
        root.destroy()

# Fonction pour afficher plus d'informations sur une ligne sélectionnée
def afficher_details():
    selected_item = treeview.focus()
    if not selected_item:
        messagebox.showwarning("Achtung", "Bitte wählen Sie eine Reise aus, um Details anzuzeigen.")
        return
    
    details = treeview.item(selected_item, "values")
    detail_message = (
        f"Reise: {details[0]}\n"
        f"Meerart: {details[1]}\n"
        f"Übernachtungen: {details[2]}\n"
        f"Städte: {details[3]}\n"
        f"Schiffstyp: {details[4]}"
    )
    messagebox.showinfo("Reise-Details", detail_message)

# Initialisation de la fenêtre principale
root = tk.Tk()
root.title("Ergebnisse_seite")
root.geometry("1000x800")
root.config(bg="lightblue")

# Charger le prénom et le solde utilisateur depuis le fichier Excel
prenom_utilisateur, kontostand_value = charger_derniere_ligne()

# Cadre (Frame) pour le menu de navigation
menu_frame = tk.Frame(root, bg="lightblue")
menu_frame.pack(side="top", fill="x")

# Ajouter des boutons "Mein Konto", "Reiseverlauf", "Abmelden" côte à côte
btn_mein_konto = tk.Button(menu_frame, text="Mein Konto", command=mein_konto, font=("Arial", 12), bg="white")
btn_mein_konto.pack(side="left", padx=10, pady=10)

btn_reiseverlauf = tk.Button(menu_frame, text="Reiseverlauf", command=reiseverlauf, font=("Arial", 12), bg="white")
btn_reiseverlauf.pack(side="left", padx=10, pady=10)

btn_abmelden = tk.Button(menu_frame, text="Abmelden", command=abmelden, font=("Arial", 12), bg="white")
btn_abmelden.pack(side="left", padx=10, pady=10)

# Affichage du nom de l'utilisateur et du solde du compte en haut à droite
kontostand_label = tk.Label(
    menu_frame,
    text=f"{prenom_utilisateur} | Kontostand: {kontostand_value}€",
    font=("Arial", 10),
    bg="lightblue",
    anchor='e'
)
kontostand_label.pack(side="right", padx=10, pady=10)

# Frame principal pour le contenu
main_frame = tk.Frame(root, bg="lightblue")
main_frame.pack(expand=True, fill="both")

# Frame pour le tableau
form_frame = tk.Frame(main_frame, bg="lightblue")
form_frame.pack(side="left", expand=True, fill="both", padx=10, pady=10)

# Titre du formulaire
form_title = tk.Label(form_frame, text="Suchergebnisse", font=("Arial", 16, "bold"), bg="lightblue")
form_title.pack(side=tk.TOP, fill=tk.X, expand=False)

# Frame pour le tableau
treeFrame = tk.Frame(form_frame)
treeFrame.pack(fill="x")

# Scrollbar pour le tableau
treeScroll = ttk.Scrollbar(treeFrame)
treeScroll.pack(side="right", fill="y")

# Tableau (Treeview)
cols = ("Reise", "Meerart", "Übernachtungen", "Städte", "Schiffstyp")
treeview = ttk.Treeview(treeFrame, show="headings", yscrollcommand=treeScroll.set, columns=cols, height=13)
treeview.pack(fill="both", expand=True)
treeScroll.config(command=treeview.yview)

# Définir la largeur de chaque colonne
for col in cols:
    treeview.column(col, width=150)
    treeview.heading(col, text=col)

# Charger les résultats filtrés et les afficher
resultats_filtrés = charger_resultats_filtrés()

# Insérer les données dans le tableau
for voyage in resultats_filtrés:
    # Formater les villes en une seule chaîne (séparée par des virgules)
    villes_str = ", ".join(voyage["Städte"])
    treeview.insert('', 'end', values=(voyage["Reise"], voyage["Meerart"], voyage["Übernachtungen"], villes_str, voyage["Schiffstyp"]))

# Frame pour les boutons en bas de page
button_frame = tk.Frame(root, bg="lightblue")
button_frame.pack(side="bottom", fill="x", pady=20)

# Bouton "Afficher Détails"
btn_afficher_details = tk.Button(button_frame, text="Details anzeigen", font=("Arial", 12), command=afficher_details, bg="lightblue")
btn_afficher_details.pack(side="left", padx=10, pady=10)

# Boutons "Zurück zur Startseite" à gauche et "Weiter" à droite
btn_retour_startseite = tk.Button(button_frame, text="Zurück zur Startseite", font=("Arial", 12), command=retour_startseite, bg="lightgreen")
btn_retour_startseite.pack(side="left", padx=10, pady=10)

btn_weiter_kabinenart = tk.Button(button_frame, text="Weiter", font=("Arial", 12), command=weiter_kabinenart, bg="lightgreen")
btn_weiter_kabinenart.pack(side="right", padx=10, pady=10)

# Lancer la boucle principale Tkinter
root.mainloop()
