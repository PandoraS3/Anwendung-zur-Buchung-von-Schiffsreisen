import os
import tkinter as tk
from tkinter import messagebox
from PIL import Image, ImageTk 
from reportlab.lib.pagesizes import letter
from reportlab.pdfgen import canvas

def enregistrer_pdf():
   
    try:
        # Chemin et nom du fichier PDF
        pdf_filename = "Buchungsübersicht.pdf"

        # Créer un canvas PDF
        c = canvas.Canvas(pdf_filename, pagesize=letter)
        c.setFont("Helvetica", 12)

        # Ajouter le contenu du PDF
        c.drawString(100, 750, "Buchungsübersicht")
        c.drawString(100, 730, "Reisepreis: 500€")
        c.drawString(100, 710, "Aktueller Kontostand: 2450€")
        c.drawString(100, 690, "Adresse: goethe straße")
        c.drawString(100, 670, "Telefonnummer: 123456")
        c.drawString(100, 650, "IBAN: 12345678")
        c.drawString(100, 630, "Zahlung & Buchung: Erfolgreich")
        c.drawString(100, 610, "Buchungsreferenznummer: 0004")

        # Sauvegarder et fermer le PDF
        c.save()

        # Afficher un message de confirmation
        messagebox.showinfo("Succès", f"Die PDF-Datei '{pdf_filename}' wurde erfolgreich gespeichert !")

    except Exception as e:
        messagebox.showerror("Erreur", f"Bei der PDF-Erstellung ist ein Fehler aufgetreten : {e}")

# Interface utilisateur
def create_summary_ui():
    root = tk.Tk()
    root.title("Buchungsübersicht_seite")
    root.geometry("1200x700")
    root.configure(bg="#F4E9DA")

    nav_frame = tk.Frame(root, bg="#F4E9DA")
    nav_frame.pack(fill=tk.X, padx=20, pady=10)

    tk.Button(nav_frame, text="Mein Konto", bg="#F4E9DA", relief=tk.FLAT, font=("Arial", 12)).pack(side=tk.LEFT, padx=20)
    tk.Button(nav_frame, text="Reiseverlauf", bg="#F4E9DA", relief=tk.FLAT, font=("Arial", 12)).pack(side=tk.LEFT, padx=20)
    tk.Button(nav_frame, text="Abmelden", bg="#F4E9DA", relief=tk.FLAT, font=("Arial", 12)).pack(side=tk.LEFT, padx=20)

    tk.Label(nav_frame, text="Kontostand    200€", bg="#F4E9DA", font=("Arial", 14, "bold")).pack(side=tk.RIGHT, padx=20)

    main_frame = tk.Frame(root, bg="#F4E9DA")
    main_frame.pack(fill=tk.BOTH, expand=True, padx=20, pady=10)

    info_frame = tk.Frame(main_frame, bg="#FFFFFF", relief=tk.RAISED, borderwidth=2)
    info_frame.pack(side=tk.LEFT, fill=tk.Y, padx=20, pady=20)

    tk.Label(info_frame, text="Buchungsübersicht", bg="#FFFFFF", font=("Arial", 16, "bold")).pack(anchor=tk.W, padx=20, pady=20)
    tk.Label(info_frame, text="Zusammenfassung der Reise", bg="#FFFFFF", font=("Arial", 14)).pack(anchor=tk.W, padx=20, pady=10)

    details = [
        "Reisepreis: 500€",
        "Aktueller Kontostand: 500€",
        "Adresse: goethe straße",
        "Telefonnummer: 123456",
        "IBAN: 12345678",
        "Zahlung & Buchung: Erfolgreich",
        "Buchungsreferenznummer: 0004"
    ]

# Fonction pour ouvrir la fenêtre Mein Konto
def ouvrir_mein_konto():
    os.system("python meinkonto.py")  # Remplacez par le script de votre interface Mein Konto

def ouvrir_startseite():
    root.destroy
    os.system("python Startseite.py")  # Remplacez par le script de votre interface Mein Konto


# Fonction pour se déconnecter
def abmelden():
    if messagebox.askyesno("Abmelden", "Möchten Sie sich wirklich abmelden?"):
      root.destroy()

# Création de l'interface principale
def create_summary_ui():
    global root
    # Créer la fenêtre principale
    root = tk.Tk()
    root.title("Buchungsübersicht")
    root.geometry("1200x700")
    root.configure(bg="#F4E9DA")  # Couleur de fond beige clair

    # Barre de navigation
    nav_frame = tk.Frame(root, bg="#F4E9DA")
    nav_frame.pack(fill=tk.X, padx=20, pady=10)

    tk.Button(nav_frame, text="Mein Konto", bg="#F4E9DA", relief=tk.FLAT, font=("Arial", 12), command=ouvrir_mein_konto).pack(side=tk.LEFT, padx=20)
    tk.Button(nav_frame, text="Startseite", bg="#F4E9DA", relief=tk.FLAT, font=("Arial", 12), command=ouvrir_startseite).pack(side=tk.LEFT, padx=20)
    tk.Button(nav_frame, text="Abmelden", bg="#F4E9DA", relief=tk.FLAT, font=("Arial", 12), command=abmelden).pack(side=tk.LEFT, padx=20)

    tk.Label(nav_frame, text="Kontostand    200€", bg="#F4E9DA", font=("Arial", 14, "bold")).pack(side=tk.RIGHT, padx=20)

    # Section centrale
    main_frame = tk.Frame(root, bg="#F4E9DA")
    main_frame.pack(fill=tk.BOTH, expand=True, padx=20, pady=10)

    # Informations de réservation à gauche
    info_frame = tk.Frame(main_frame, bg="#FFFFFF", relief=tk.RAISED, borderwidth=2)
    info_frame.pack(side=tk.LEFT, fill=tk.Y, padx=20, pady=20)

    tk.Label(info_frame, text="Buchungsübersicht", bg="#FFFFFF", font=("Arial", 16, "bold")).pack(anchor=tk.W, padx=20, pady=20)
    tk.Label(info_frame, text="Zusammenfassung der Reise", bg="#FFFFFF", font=("Arial", 14)).pack(anchor=tk.W, padx=20, pady=10)

    # Détails de la réservation
    details = [
        "Reisepreis: 500€",
        "Aktueller Kontostand: 2450€",
        "Adresse: goethe straße",
        "Telefonnummer: 123456",
        "IBAN: 12345678",
        "Zahlung & Buchung: Erfolgreich",
        "Buchungsreferenznummer: 0004"
    ]

    for detail in details:
        tk.Label(info_frame, text=detail, bg="#FFFFFF", font=("Arial", 12)).pack(anchor=tk.W, padx=20, pady=5)

    # Bouton "Als pdf herunterladen"
    tk.Button(info_frame, text="Als pdf herunterladen", bg="#B3D4E0", font=("Arial", 14), relief=tk.RAISED, padx=10, pady=5, command=enregistrer_pdf).pack(pady=20)

    # Image à droite
    image_frame = tk.Frame(main_frame, bg="#F4E9DA")
    image_frame.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True, padx=20, pady=20)

    # Charger une image de plage
    try:
        # Charger l'image avec Pillow
        beach_image = Image.open("bilder/page8.jpeg")  # Remplacez par le chemin de votre image
        # Redimensionner l'image pour s'adapter à la fenêtre
        beach_image = beach_image.resize((700, 950))  
        beach_photo = ImageTk.PhotoImage(beach_image)

        image_label = tk.Label(image_frame, image=beach_photo, bg="#F4E9DA")
        image_label.image = beach_photo  # Conserver une référence pour éviter le garbage collector
        image_label.pack(fill=tk.BOTH, expand=True)
    except Exception as e:
        tk.Label(image_frame, text="Bild nicht verfügbar", bg="#F4E9DA", font=("Arial", 14)).pack(fill=tk.BOTH, expand=True)
        print(f"Fehler beim Laden der Bild : {e}")

    root.mainloop()

# Lancer l'application
create_summary_ui()
