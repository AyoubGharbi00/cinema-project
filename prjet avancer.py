"""
Cinema Reservation App - Tkinter (Amélioré)
Fichier: tkinter_cinema_reservation_v3.py
Description: Application Tkinter complète avec:
 - Page de Login (compte admin par défaut)
 - Page d'Inscription pour nouveaux utilisateurs
 - Fenêtre principale avec barre de menu
 - Pages: Réservation avec Canvas, Gérer Films (CRUD), Gérer Séances
 - Stockage: SQLite (fichier cinema.db)
 - Thème: Dark mode cinéma (noir + or)
 - Export reçu texte + export Excel avec pandas
 - Canvas pour meilleure visualisation des sièges
 - Statistiques avec pandas ET matplotlib pour les graphiques
 - Ajout de films depuis la réservation
 - Nettoyage automatique après fin des films

Exécuter: python tkinter_cinema_reservation_v3.py
Dépendances: pip install pandas openpyxl matplotlib

Auteur: Ayoub / LensArc - Version améliorée avec graphiques
"""

import sqlite3
import os
import tkinter as tk
from tkinter import ttk, messagebox, simpledialog, filedialog
from datetime import datetime, timedelta
import pandas as pd
import hashlib
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from matplotlib.figure import Figure

DB_FILE = "cinema.db"
ADMIN_USER = "admin"
ADMIN_PASS = "admin123"

# UI constants
BG = "#121213"
FG = "#f5e8d6"
ACCENT = "#d4af37"  # gold
PANEL = "#1c1c1c"
BUTTON_BG = "#2b2b2b"
DISABLED_BG = "#6b6b6b"
SELECTED_BG = "#ffd700"
PREMIUM_BG = "#8b0000"
AVAILABLE_BG = "#2b5a2b"
HOVER_BG = "#4a4a00"

# ---------- Database helpers ----------

def init_db(path=DB_FILE):
    newdb = not os.path.exists(path)
    conn = sqlite3.connect(path)
    cur = conn.cursor()
    
    # films
    cur.execute('''
        CREATE TABLE IF NOT EXISTS films (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            title TEXT NOT NULL,
            duration INTEGER,
            description TEXT
        )
    ''')
    
    # shows (séances)
    cur.execute('''
        CREATE TABLE IF NOT EXISTS shows (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            film_id INTEGER,
            showtime TEXT,
            room TEXT DEFAULT 'A',
            FOREIGN KEY(film_id) REFERENCES films(id)
        )
    ''')
    
    # bookings
    cur.execute('''
        CREATE TABLE IF NOT EXISTS bookings (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            show_id INTEGER,
            row INTEGER,
            col INTEGER,
            client_name TEXT,
            client_phone TEXT,
            booked_at TEXT,
            FOREIGN KEY(show_id) REFERENCES shows(id)
        )
    ''')
    
    # users table for registration
    cur.execute('''
        CREATE TABLE IF NOT EXISTS users (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            username TEXT UNIQUE NOT NULL,
            password TEXT NOT NULL,
            email TEXT,
            full_name TEXT,
            created_at TEXT
        )
    ''')
    
    conn.commit()

    # seed films (INCLUANT KANTRA, DACHRA, SAHBEK RAJEL)
    if newdb:
        films_to_add = [
            ("Spiderverse (2D)", 117, "Animation - Aventures"),
            ("Interstellar (IMAX)", 169, "Science-fiction - Drame"),
            ("Oppenheimer", 180, "Biographie - Drame historique"),
            ("Kantra", 120, "Drame - Thriller marocain"),
            ("Dachra", 115, "Horreur - Mystère"),
            ("Sahbek Rajel", 110, "Comédie - Drame marocain")
        ]
        
        for title, duration, description in films_to_add:
            cur.execute("INSERT INTO films (title, duration, description) VALUES (?, ?, ?)",
                        (title, duration, description))
        
        conn.commit()
        
        # Créer des séances pour tous les films
        cur.execute("SELECT id, title FROM films")
        all_films = cur.fetchall()
        
        # Heures de séances communes
        showtimes = ['14:00', '17:30', '20:00', '22:30']
        
        for film_id, film_title in all_films:
            # Déterminer la salle en fonction du film
            if "IMAX" in film_title:
                room = "IMAX"
            elif film_title in ["Kantra", "Dachra", "Sahbek Rajel"]:
                room = "B"  # Salle spéciale pour films marocains
            else:
                room = "A"
            
            # Ajouter 2-3 séances par film
            for i, showtime in enumerate(showtimes[:3] if "Sahbek Rajel" in film_title else showtimes[:4]):
                cur.execute("INSERT INTO shows (film_id, showtime, room) VALUES (?, ?, ?)",
                           (film_id, showtime, room))
        
        # Create admin user with hashed password
        admin_password_hash = hashlib.sha256(ADMIN_PASS.encode()).hexdigest()
        cur.execute("INSERT OR IGNORE INTO users (username, password, email, full_name, created_at) VALUES (?, ?, ?, ?, ?)",
                   (ADMIN_USER, admin_password_hash, "admin@lensarc.com", "Administrateur", datetime.now().strftime("%Y-%m-%d %H:%M:%S")))
        
        conn.commit()

    return conn

def hash_password(password):
    return hashlib.sha256(password.encode()).hexdigest()

# ---------- Main App ----------
class CinemaApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("LensArc - Réservation de billets")
        self.geometry("1200x750")
        self.configure(bg=BG)
        self.resizable(True, True)

        # db
        self.conn = init_db()
        self.cur = self.conn.cursor()
        
        # Vérifier si la base contient des films
        self.cur.execute("SELECT COUNT(*) FROM films")
        film_count = self.cur.fetchone()[0]
        if film_count == 0:
            print("⚠️ Aucun film dans la base de données, création de films par défaut...")
            # Recréer les films par défaut
            films_to_add = [
                ("Spiderverse (2D)", 117, "Animation - Aventures"),
                ("Interstellar (IMAX)", 169, "Science-fiction - Drame"),
                ("Oppenheimer", 180, "Biographie - Drame historique"),
                ("Kantra", 120, "Drame - Thriller marocain"),
                ("Dachra", 115, "Horreur - Mystère"),
                ("Sahbek Rajel", 110, "Comédie - Drame marocain")
            ]
            
            for title, duration, description in films_to_add:
                self.cur.execute("INSERT INTO films (title, duration, description) VALUES (?, ?, ?)",
                                (title, duration, description))
            
            self.cur.execute("SELECT id FROM films")
            film_ids = [row[0] for row in self.cur.fetchall()]
            
            # Ajouter des séances pour chaque film
            showtimes = ['14:00', '17:30', '20:00', '22:30']
            for film_id in film_ids:
                room = "IMAX" if film_id == 2 else "B" if film_id in [4, 5, 6] else "A"
                for showtime in showtimes[:4]:
                    self.cur.execute("INSERT INTO shows (film_id, showtime, room) VALUES (?, ?, ?)",
                                   (film_id, showtime, room))
            
            self.conn.commit()
            print("✅ Films par défaut créés avec succès")

        # common UI variables
        self.current_user = None
        self.user_role = None  # 'admin' or 'user'

        # create containers
        self._create_login()
        
        # Démarrer le nettoyage automatique après 10 secondes
        self.after(10000, self._auto_clean_reservations)
        
    def _get_show_end_time(self, show_id):
        """Calculer l'heure de fin d'une séance (heure début + durée du film)"""
        self.cur.execute('''
            SELECT s.showtime, f.duration 
            FROM shows s 
            JOIN films f ON s.film_id = f.id 
            WHERE s.id = ?
        ''', (show_id,))
        result = self.cur.fetchone()
        
        if result:
            showtime_str, duration_minutes = result
            if showtime_str and duration_minutes:
                try:
                    # Convertir l'heure de début en objet datetime
                    showtime = datetime.strptime(showtime_str, "%H:%M")
                    # Ajouter la durée du film
                    total_minutes = showtime.hour * 60 + showtime.minute + duration_minutes
                    end_hour = total_minutes // 60
                    end_minute = total_minutes % 60
                    
                    # Format 24h
                    end_time_str = f"{end_hour:02d}:{end_minute:02d}"
                    return end_time_str
                except Exception as e:
                    print(f"Erreur calcul heure fin: {e}")
        
        # Fallback: ajouter 2 heures par défaut
        if result and result[0]:
            try:
                showtime = datetime.strptime(result[0], "%H:%M")
                end_time = showtime + timedelta(hours=2)
                return end_time.strftime("%H:%M")
            except:
                pass
        
        return "23:59"

    # ------------- Login -------------
    def _create_login(self):
        # clear
        for w in self.winfo_children():
            w.destroy()

        frm = tk.Frame(self, bg=BG)
        frm.place(relx=0.5, rely=0.45, anchor=tk.CENTER)

        title = tk.Label(frm, text="🎬 LensArc Cinema", bg=BG, fg=ACCENT, font=('Arial', 28, 'bold'))
        title.pack(pady=(0, 10))

        sub = tk.Label(frm, text="Connexion", bg=BG, fg=FG, font=('Arial', 14))
        sub.pack()

        lbl_user = tk.Label(frm, text="Utilisateur:", bg=BG, fg=FG, font=('Arial', 10))
        lbl_user.pack(pady=(12, 2), anchor='w')
        self.ent_user = ttk.Entry(frm, width=30, font=('Arial', 11))
        self.ent_user.pack(ipady=4)

        lbl_pass = tk.Label(frm, text="Mot de passe:", bg=BG, fg=FG, font=('Arial', 10))
        lbl_pass.pack(pady=(8, 2), anchor='w')
        self.ent_pass = ttk.Entry(frm, show='●', width=30, font=('Arial', 11))
        self.ent_pass.pack(ipady=4)
        
        # Bind Enter key
        self.ent_pass.bind('<Return>', lambda e: self._login())

        btn_frame = tk.Frame(frm, bg=BG)
        btn_frame.pack(pady=16)
        login_btn = tk.Button(btn_frame, text="Se connecter", command=self._login, 
                              bg=ACCENT, fg=BG, font=('Arial', 10, 'bold'),
                              padx=20, pady=8, cursor='hand2')
        login_btn.pack(side=tk.LEFT, padx=6)
        
        register_btn = tk.Button(btn_frame, text="Créer un compte", command=self._show_register, 
                               bg=BUTTON_BG, fg=FG, font=('Arial', 10),
                               padx=20, pady=8, cursor='hand2')
        register_btn.pack(side=tk.LEFT, padx=6)

        footer = tk.Label(frm, text="💡 Compte admin: admin / admin123", 
                         bg=BG, fg=FG, font=('Arial', 9, 'italic'))
        footer.pack(pady=(10, 0))

    def _login(self):
        username = self.ent_user.get().strip()
        password = self.ent_pass.get().strip()
        
        if not username or not password:
            messagebox.showwarning("Attention", "Veuillez remplir tous les champs")
            return
        
        # Check for admin first
        if username == ADMIN_USER and password == ADMIN_PASS:
            self.current_user = username
            self.user_role = 'admin'
            self._create_main_ui()
            return
        
        # Check in database for regular users
        password_hash = hash_password(password)
        self.cur.execute("SELECT username FROM users WHERE username=? AND password=?", 
                        (username, password_hash))
        user = self.cur.fetchone()
        
        if user:
            self.current_user = user[0]
            self.user_role = 'user'
            self._create_main_ui()
        else:
            messagebox.showerror("Erreur", "❌ Identifiants invalides")

    def _show_register(self):
        win = tk.Toplevel(self)
        win.title("Créer un compte")
        win.geometry("450x500")
        win.configure(bg=BG)
        win.transient(self)
        win.grab_set()
        win.resizable(False, False)

        # Center the window
        win.update_idletasks()
        x = (win.winfo_screenwidth() // 2) - (win.winfo_width() // 2)
        y = (win.winfo_screenheight() // 2) - (win.winfo_height() // 2)
        win.geometry(f"+{x}+{y}")

        title = tk.Label(win, text="🎬 Créer un compte", bg=BG, fg=ACCENT, 
                        font=('Arial', 20, 'bold'))
        title.pack(pady=20)

        # Form frame
        form_frame = tk.Frame(win, bg=BG)
        form_frame.pack(fill=tk.BOTH, expand=True, padx=40, pady=10)

        # Full Name
        tk.Label(form_frame, text="Nom complet:", bg=BG, fg=FG, 
                font=('Arial', 10)).pack(anchor='w', pady=(10, 2))
        full_name_entry = ttk.Entry(form_frame, width=35, font=('Arial', 11))
        full_name_entry.pack(fill=tk.X, pady=(0, 10))
        full_name_entry.focus()

        # Email
        tk.Label(form_frame, text="Email:", bg=BG, fg=FG, 
                font=('Arial', 10)).pack(anchor='w', pady=(5, 2))
        email_entry = ttk.Entry(form_frame, width=35, font=('Arial', 11))
        email_entry.pack(fill=tk.X, pady=(0, 10))

        # Username
        tk.Label(form_frame, text="Nom d'utilisateur:", bg=BG, fg=FG, 
                font=('Arial', 10)).pack(anchor='w', pady=(5, 2))
        username_entry = ttk.Entry(form_frame, width=35, font=('Arial', 11))
        username_entry.pack(fill=tk.X, pady=(0, 10))

        # Password
        tk.Label(form_frame, text="Mot de passe:", bg=BG, fg=FG, 
                font=('Arial', 10)).pack(anchor='w', pady=(5, 2))
        password_entry = ttk.Entry(form_frame, show='●', width=35, font=('Arial', 11))
        password_entry.pack(fill=tk.X, pady=(0, 10))

        # Confirm Password
        tk.Label(form_frame, text="Confirmer le mot de passe:", bg=BG, fg=FG, 
                font=('Arial', 10)).pack(anchor='w', pady=(5, 2))
        confirm_password_entry = ttk.Entry(form_frame, show='●', width=35, font=('Arial', 11))
        confirm_password_entry.pack(fill=tk.X, pady=(0, 20))

        def register_user():
            full_name = full_name_entry.get().strip()
            email = email_entry.get().strip()
            username = username_entry.get().strip()
            password = password_entry.get().strip()
            confirm_password = confirm_password_entry.get().strip()

            # Validation
            if not all([full_name, email, username, password, confirm_password]):
                messagebox.showwarning("Attention", "Veuillez remplir tous les champs")
                return
            
            if password != confirm_password:
                messagebox.showerror("Erreur", "Les mots de passe ne correspondent pas")
                return
            
            if len(password) < 6:
                messagebox.showwarning("Attention", "Le mot de passe doit contenir au moins 6 caractères")
                return
            
            if username == ADMIN_USER:
                messagebox.showwarning("Attention", "Ce nom d'utilisateur est réservé")
                return

            try:
                # Check if username already exists
                self.cur.execute("SELECT id FROM users WHERE username=?", (username,))
                if self.cur.fetchone():
                    messagebox.showerror("Erreur", "Ce nom d'utilisateur existe déjà")
                    return

                # Insert new user
                password_hash = hash_password(password)
                created_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                
                self.cur.execute(
                    "INSERT INTO users (username, password, email, full_name, created_at) VALUES (?, ?, ?, ?, ?)",
                    (username, password_hash, email, full_name, created_at)
                )
                self.conn.commit()
                
                messagebox.showinfo("✅ Succès", "Compte créé avec succès! Vous pouvez maintenant vous connecter.")
                win.destroy()
                
            except sqlite3.Error as e:
                messagebox.showerror("Erreur", f"Erreur lors de la création du compte: {e}")

        # Register button
        register_btn = tk.Button(form_frame, text="Créer mon compte", 
                               command=register_user, bg=ACCENT, fg=BG,
                               font=('Arial', 12, 'bold'), padx=30, pady=10,
                               cursor='hand2')
        register_btn.pack(pady=10)

        # Back to login
        back_btn = tk.Button(form_frame, text="← Retour à la connexion", 
                           command=win.destroy, bg=BUTTON_BG, fg=FG,
                           font=('Arial', 9), padx=10, pady=5,
                           cursor='hand2')
        back_btn.pack(pady=5)

    # ------------- Main UI (after login) -------------
    def _create_main_ui(self):
        for w in self.winfo_children():
            w.destroy()

        # Menu
        menubar = tk.Menu(self, bg=PANEL, fg=FG)
        
        filem = tk.Menu(menubar, tearoff=0, bg=PANEL, fg=FG)
        
        # Seul l'admin peut sauvegarder la DB
        if self.user_role == 'admin':
            filem.add_command(label="💾 Sauvegarder DB", command=self._save_db)
        
        filem.add_command(label="📊 Exporter réservations (Excel)", command=self._export_bookings_excel)
        filem.add_command(label="📄 Exporter réservations (TXT)", command=self._export_all_bookings)
        filem.add_separator()
        
        # User management (admin only)
        if self.user_role == 'admin':
            filem.add_command(label="👁️ Prévisualiser nettoyage", command=self._preview_cleanup)
            filem.add_command(label="🧹 Nettoyer réservations", command=self._clean_expired_reservations)
            filem.add_command(label="🎬 Vider réservations film", command=self._clear_film_reservations)
            filem.add_separator()
            filem.add_command(label="👥 Gérer utilisateurs", command=self._manage_users)
            filem.add_separator()
        
        filem.add_command(label="🔓 Déconnexion", command=self._logout)
        filem.add_command(label="❌ Quitter", command=self.destroy)
        
        menubar.add_cascade(label="Fichier", menu=filem)

        manage = tk.Menu(menubar, tearoff=0, bg=PANEL, fg=FG)
        manage.add_command(label="🎟️ Réservations", command=self.show_reservation_page)
        manage.add_command(label="📈 Statistiques", command=self.show_statistics)
        
        # Seul l'admin peut gérer les films et séances
        if self.user_role == 'admin':
            manage.add_separator()
            manage.add_command(label="🎬 Gérer films", command=self.show_manage_films)
            manage.add_command(label="🎞️ Gérer séances", command=self.show_manage_shows)
    
        menubar.add_cascade(label="Gestion", menu=manage)

        helpm = tk.Menu(menubar, tearoff=0, bg=PANEL, fg=FG)
        helpm.add_command(label="ℹ️ À propos", command=self._about)
        menubar.add_cascade(label="Aide", menu=helpm)

        self.config(menu=menubar)

        # header avec indication du rôle
        header = tk.Frame(self, bg=PANEL, height=80)
        header.pack(fill=tk.X)
        
        role_text = "Administrateur" if self.user_role == 'admin' else "Utilisateur"
        htitle = tk.Label(header, text=f"👤 Bienvenue, {self.current_user} ({role_text})", 
                         bg=PANEL, fg=ACCENT, font=('Arial', 18, 'bold'))
        htitle.pack(side=tk.LEFT, padx=12, pady=12)
        
        subtitle = tk.Label(header, text="LensArc - Système de réservation de cinéma", 
                           bg=PANEL, fg=FG, font=('Arial', 11))
        subtitle.pack(side=tk.LEFT, padx=6)

        # main content area
        self.content = tk.Frame(self, bg=BG)
        self.content.pack(fill=tk.BOTH, expand=True)

        # default page
        self.show_reservation_page()

    def _manage_users(self):
        if self.user_role != 'admin':
            messagebox.showwarning("Accès refusé", "❌ Cette fonctionnalité est réservée à l'administrateur")
            return
            
        for w in self.content.winfo_children():
            w.destroy()
        frm = tk.Frame(self.content, bg=BG)
        frm.pack(fill=tk.BOTH, expand=True, padx=12, pady=12)

        top = tk.Frame(frm, bg=BG)
        top.pack(fill=tk.X, pady=(0, 10))
        
        tk.Label(top, text="👥 Gérer Utilisateurs", bg=BG, fg=ACCENT, 
                font=('Arial', 16, 'bold')).pack(side=tk.LEFT)

        # Treeview for users
        style = ttk.Style()
        style.theme_use('clam')
        style.configure("Treeview", background=PANEL, foreground=FG, 
                       fieldbackground=PANEL, borderwidth=0)
        style.configure("Treeview.Heading", background=BUTTON_BG, foreground=ACCENT,
                       font=('Arial', 10, 'bold'))
        style.map('Treeview', background=[('selected', ACCENT)])

        cols = ("id", "username", "email", "full_name", "created_at")
        tree = ttk.Treeview(frm, columns=cols, show='headings', height=15)
        tree.heading("id", text="ID")
        tree.heading("username", text="Utilisateur")
        tree.heading("email", text="Email")
        tree.heading("full_name", text="Nom complet")
        tree.heading("created_at", text="Créé le")
        
        tree.column("id", width=50, anchor='center')
        tree.column("username", width=120, anchor='w')
        tree.column("email", width=180, anchor='w')
        tree.column("full_name", width=150, anchor='w')
        tree.column("created_at", width=120, anchor='center')
        
        # Scrollbar
        scrollbar = ttk.Scrollbar(frm, orient=tk.VERTICAL, command=tree.yview)
        tree.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        tree.pack(fill=tk.BOTH, expand=True, pady=10)

        # actions
        action_frame = tk.Frame(frm, bg=BG)
        action_frame.pack(pady=10)
        
        tk.Button(action_frame, text="🗑️ Supprimer", bg=PREMIUM_BG, fg=FG, 
                 command=lambda: self._delete_user(tree), padx=15, pady=5,
                 cursor='hand2').pack(side=tk.LEFT, padx=6)
        
        tk.Button(action_frame, text="🔄 Rafraîchir", bg=BUTTON_BG, fg=FG, 
                 command=lambda: self._load_users(tree), padx=15, pady=5,
                 cursor='hand2').pack(side=tk.LEFT, padx=6)

        self._load_users(tree)

    def _load_users(self, tree):
        for i in tree.get_children():
            tree.delete(i)
        self.cur.execute("SELECT id, username, email, full_name, created_at FROM users WHERE username != ? ORDER BY id", (ADMIN_USER,))
        for row in self.cur.fetchall():
            tree.insert('', tk.END, values=row)

    def _delete_user(self, tree):
        sel = tree.selection()
        if not sel:
            messagebox.showwarning("Attention", "Sélectionnez un utilisateur à supprimer")
            return
        
        vals = tree.item(sel[0])['values']
        user_id = vals[0]
        username = vals[1]
        
        if messagebox.askyesno("Confirmer", 
                              f"Supprimer l'utilisateur '{username}'?\n\n⚠️ Cela supprimera aussi toutes ses réservations."):
            # Delete user's bookings first
            self.cur.execute("DELETE FROM bookings WHERE client_name=?", (username,))
            # Delete user
            self.cur.execute("DELETE FROM users WHERE id=?", (user_id,))
            self.conn.commit()
            self._load_users(tree)
            messagebox.showinfo("✅ Succès", "Utilisateur supprimé")

    def _save_db(self):
        if self.user_role != 'admin':
            messagebox.showwarning("Accès refusé", "❌ Cette fonctionnalité est réservée à l'administrateur")
            return
            
        self.conn.commit()
        messagebox.showinfo("✅ Succès", "Base de données sauvegardée")

    def _logout(self):
        self.current_user = None
        self.user_role = None
        self._create_login()

    def _about(self):
        msg = """🎬 LensArc Cinema
        
Version: 3.0 (Améliorée avec Graphiques)
Développeur: Ayoub
Features: 
• Gestion complète des films et séances
• Réservation visuelle avec Canvas
• Export Excel et TXT
• Statistiques détaillées avec pandas et matplotlib
• Graphiques et courbes intégrées
• Interface Dark Mode élégante
• Système d'inscription et connexion
• Films inclus: Spiderverse, Interstellar, Oppenheimer, 
  Kantra, Dachra, Sahbek Rajel
• Ajout de films depuis la réservation
• Nettoyage automatique après fin des films
        
© 2024 LensArc - Tous droits réservés"""
        messagebox.showinfo("À propos", msg)

    # --- Export Functions ---
    def _export_bookings_excel(self):
        try:
            query = '''
                SELECT f.title as Film, s.showtime as Séance, s.room as Salle,
                       b.client_name as Client, b.client_phone as Téléphone,
                       b.row as Rang, b.col as Siège, b.booked_at as "Réservé le"
                FROM bookings b
                JOIN shows s ON b.show_id = s.id
                JOIN films f ON s.film_id = f.id
                ORDER BY b.booked_at DESC
            '''
            df = pd.read_sql_query(query, self.conn)
            
            if df.empty:
                messagebox.showwarning("Attention", "Aucune réservation à exporter")
                return
            
            filename = filedialog.asksaveasfilename(
                defaultextension=".xlsx",
                filetypes=[("Fichiers Excel", "*.xlsx"), ("Tous les fichiers", "*.*")],
                title="Exporter les réservations en Excel"
            )
            
            if filename:
                # Convert row/col to seat IDs
                df['Siège'] = df.apply(lambda x: f"{chr(65 + x['Rang'])}{x['Siège'] + 1}", axis=1)
                df = df.drop(['Rang'], axis=1)
                
                df.to_excel(filename, index=False, engine='openpyxl')
                messagebox.showinfo("✅ Succès", f"Réservations exportées vers:\n{filename}")
                
        except Exception as e:
            messagebox.showerror("Erreur", f"Erreur lors de l'export Excel: {e}")

    def _export_all_bookings(self):
        try:
            self.cur.execute('''
                SELECT f.title, s.showtime, s.room, b.client_name, b.client_phone,
                       b.row, b.col, b.booked_at
                FROM bookings b
                JOIN shows s ON b.show_id = s.id
                JOIN films f ON s.film_id = f.id
                ORDER BY b.booked_at DESC
            ''')
            bookings = self.cur.fetchall()
            
            if not bookings:
                messagebox.showwarning("Attention", "Aucune réservation à exporter")
                return
            
            filename = filedialog.asksaveasfilename(
                defaultextension=".txt",
                filetypes=[("Fichiers texte", "*.txt"), ("Tous les fichiers", "*.*")],
                title="Exporter les réservations en TXT"
            )
            
            if filename:
                with open(filename, 'w', encoding='utf-8') as f:
                    f.write("LENSARC CINEMA - EXPORT DES RÉSERVATIONS\n")
                    f.write("="*60 + "\n\n")
                    
                    for booking in bookings:
                        title, showtime, room, client, phone, row, col, booked_at = booking
                        seat_id = f"{chr(65 + row)}{col + 1}"
                        
                        f.write(f"🎬 Film: {title}\n")
                        f.write(f"🕒 Séance: {showtime} - Salle {room}\n")
                        f.write(f"💺 Siège: {seat_id}\n")
                        f.write(f"👤 Client: {client}\n")
                        f.write(f"📞 Téléphone: {phone}\n")
                        f.write(f"📅 Réservé le: {booked_at}\n")
                        f.write("-"*40 + "\n")
                
                messagebox.showinfo("✅ Succès", f"Réservations exportées vers:\n{filename}")
                
        except Exception as e:
            messagebox.showerror("Erreur", f"Erreur lors de l'export TXT: {e}")

    # --- Nettoyage des réservations ---
    def _preview_cleanup(self):
        """Prévisualiser ce qui va être nettoyé"""
        if self.user_role != 'admin':
            messagebox.showwarning("Accès refusé", "❌ Seul l'administrateur peut voir cette information")
            return
        
        current_time = datetime.now().strftime("%H:%M")
        
        self.cur.execute('''
            SELECT s.id, s.showtime, f.title, f.duration, 
                   COUNT(b.id) as reservation_count
            FROM shows s 
            JOIN films f ON s.film_id = f.id 
            LEFT JOIN bookings b ON s.id = b.show_id
            WHERE b.id IS NOT NULL
            GROUP BY s.id, s.showtime, f.title, f.duration
            ORDER BY s.showtime
        ''')
        
        shows_info = []
        
        for show_id, showtime, film_title, duration, reservation_count in self.cur.fetchall():
            if reservation_count > 0:
                end_time = self._get_show_end_time(show_id)
                status = "⚠️ À NETTOYER" if current_time >= end_time else "🟢 EN COURS/À VENIR"
                shows_info.append({
                    'film': film_title,
                    'showtime': showtime,
                    'end_time': end_time,
                    'duration': duration,
                    'reservations': reservation_count,
                    'status': status,
                    'show_id': show_id
                })
        
        if not shows_info:
            messagebox.showinfo("Prévisualisation", "Aucune réservation active trouvée.")
            return
        
        # Créer une fenêtre de prévisualisation
        win = tk.Toplevel(self)
        win.title("Prévisualisation du nettoyage")
        win.geometry("700x500")
        win.configure(bg=BG)
        win.transient(self)
        win.grab_set()
        
        tk.Label(win, text="👁️ PRÉVISUALISATION DU NETTOYAGE", bg=BG, fg=ACCENT,
                font=('Arial', 14, 'bold')).pack(pady=10)
        
        tk.Label(win, text=f"Heure actuelle: {current_time}", bg=BG, fg=FG,
                font=('Arial', 10, 'italic')).pack()
        
        # Frame avec scrollbar
        frame = tk.Frame(win, bg=BG)
        frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        # Canvas pour le scrolling
        canvas = tk.Canvas(frame, bg=BG, highlightthickness=0)
        scrollbar = ttk.Scrollbar(frame, orient=tk.VERTICAL, command=canvas.yview)
        scrollable_frame = tk.Frame(canvas, bg=BG)
        
        scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )
        
        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        
        # Afficher les informations
        for i, info in enumerate(shows_info):
            row_frame = tk.Frame(scrollable_frame, bg=PANEL if i % 2 == 0 else BG)
            row_frame.pack(fill=tk.X, padx=5, pady=2)
            
            # Film et heure
            tk.Label(row_frame, text=f"🎬 {info['film']}", bg=row_frame['bg'], fg=FG,
                    font=('Arial', 10, 'bold'), width=25, anchor='w').pack(side=tk.LEFT, padx=5)
            
            tk.Label(row_frame, text=f"🕒 {info['showtime']} → {info['end_time']}",
                    bg=row_frame['bg'], fg=FG, font=('Arial', 9), width=20).pack(side=tk.LEFT, padx=5)
            
            tk.Label(row_frame, text=f"🎟️ {info['reservations']} réservations",
                    bg=row_frame['bg'], fg=FG, font=('Arial', 9), width=15).pack(side=tk.LEFT, padx=5)
            
            tk.Label(row_frame, text=info['status'],
                    bg=row_frame['bg'], 
                    fg=PREMIUM_BG if "NETTOYER" in info['status'] else AVAILABLE_BG,
                    font=('Arial', 9, 'bold')).pack(side=tk.LEFT, padx=5)
        
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        # Boutons
        btn_frame = tk.Frame(win, bg=BG)
        btn_frame.pack(pady=10)
        
        tk.Button(btn_frame, text="🧹 Exécuter le nettoyage", command=self._clean_expired_reservations,
                 bg=ACCENT, fg=BG, font=('Arial', 10, 'bold'),
                 padx=15, pady=5, cursor='hand2').pack(side=tk.LEFT, padx=10)
        
        tk.Button(btn_frame, text="Fermer", command=win.destroy,
                 bg=BUTTON_BG, fg=FG, font=('Arial', 10),
                 padx=15, pady=5, cursor='hand2').pack(side=tk.LEFT, padx=10)

    def _clean_expired_reservations(self):
        """Nettoyer les réservations après la fin des films"""
        if self.user_role != 'admin':
            messagebox.showwarning("Accès refusé", "❌ Seul l'administrateur peut nettoyer les réservations")
            return
        
        current_time = datetime.now().strftime("%H:%M")
        
        # Compter les réservations avant nettoyage
        self.cur.execute("SELECT COUNT(*) FROM bookings")
        before_count = self.cur.fetchone()[0]
        
        # Récupérer toutes les séances avec leurs réservations
        self.cur.execute('''
            SELECT DISTINCT s.id, s.showtime, f.duration, f.title 
            FROM shows s 
            JOIN films f ON s.film_id = f.id 
            WHERE EXISTS (SELECT 1 FROM bookings b WHERE b.show_id = s.id)
        ''')
        
        shows_to_clean = []
        for show_id, showtime, duration, film_title in self.cur.fetchall():
            # Calculer l'heure de fin du film
            end_time = self._get_show_end_time(show_id)
            
            # Si l'heure actuelle est après l'heure de fin du film
            if current_time >= end_time:
                shows_to_clean.append((show_id, film_title, showtime, end_time))
        
        deleted_count = 0
        cleaned_details = []
        
        # Supprimer les réservations des films terminés
        for show_id, film_title, showtime, end_time in shows_to_clean:
            # Compter les réservations pour cette séance
            self.cur.execute("SELECT COUNT(*) FROM bookings WHERE show_id = ?", (show_id,))
            show_count = self.cur.fetchone()[0]
            
            # Supprimer les réservations
            self.cur.execute("DELETE FROM bookings WHERE show_id = ?", (show_id,))
            deleted_count += self.cur.rowcount
            
            cleaned_details.append(f"• {film_title} ({showtime} → {end_time}): {show_count} réservations")
        
        self.conn.commit()
        
        # Si on est sur la page de réservation, rafraîchir
        if hasattr(self, 'current_show_id') and self.current_show_id:
            # Vérifier si la séance actuelle a été nettoyée
            if any(show_id == self.current_show_id for show_id, _, _, _ in shows_to_clean):
                self._load_seats_layout()
        
        # Afficher un rapport détaillé
        if cleaned_details:
            report = f"🧹 NETTOYAGE TERMINÉ\n\n"
            report += f"Réservations supprimées: {deleted_count}\n"
            report += f"Réservations restantes: {before_count - deleted_count}\n\n"
            report += "Films nettoyés:\n"
            report += "\n".join(cleaned_details)
            
            messagebox.showinfo("Nettoyage terminé", report)
        else:
            messagebox.showinfo("Info", "Aucune réservation à nettoyer.\nTous les films sont encore en cours ou à venir.")

    def _auto_clean_reservations(self):
        """Nettoyage automatique des réservations - basé sur la fin des films"""
        current_time = datetime.now().strftime("%H:%M")
        
        # Récupérer les séances terminées
        self.cur.execute('''
            SELECT s.id, s.showtime, f.duration 
            FROM shows s 
            JOIN films f ON s.film_id = f.id 
            WHERE EXISTS (SELECT 1 FROM bookings b WHERE b.show_id = s.id)
        ''')
        
        cleaned_shows = []
        
        for show_id, showtime, duration in self.cur.fetchall():
            # Calculer l'heure de fin
            end_time = self._get_show_end_time(show_id)
            
            # Si le film est terminé
            if current_time >= end_time:
                self.cur.execute("DELETE FROM bookings WHERE show_id = ?", (show_id,))
                deleted = self.cur.rowcount
                if deleted > 0:
                    cleaned_shows.append(show_id)
        
        if cleaned_shows:
            self.conn.commit()
            print(f"[Auto-clean] {len(cleaned_shows)} séances nettoyées à {current_time}")
            
            # Rafraîchir l'affichage si la séance actuelle est concernée
            if hasattr(self, 'current_show_id') and self.current_show_id in cleaned_shows:
                self._load_seats_layout()
                print(f"[Auto-clean] Séance actuelle nettoyée, rafraîchissement de l'affichage")
        
        # Planifier le prochain nettoyage dans 1 minute
        self.after(60000, self._auto_clean_reservations)

    def _clear_film_reservations(self):
        """Vider toutes les réservations d'un film spécifique"""
        if self.user_role != 'admin':
            messagebox.showwarning("Accès refusé", "❌ Seul l'administrateur peut effectuer cette opération")
            return
        
        # Créer une fenêtre de sélection
        win = tk.Toplevel(self)
        win.title("Vider les réservations d'un film")
        win.geometry("400x200")
        win.configure(bg=BG)
        win.transient(self)
        win.grab_set()
        
        tk.Label(win, text="🎬 Sélectionner un film", bg=BG, fg=ACCENT, 
                font=('Arial', 14, 'bold')).pack(pady=15)
        
        tk.Label(win, text="Film:", bg=BG, fg=FG).pack(pady=(10, 5))
        
        films = self.cur.execute("SELECT id, title FROM films ORDER BY title").fetchall()
        film_map = {r[1]: r[0] for r in films}
        
        film_cb = ttk.Combobox(win, values=list(film_map.keys()), state='readonly', width=35)
        film_cb.pack(pady=5)
        
        if films:
            film_cb.set(films[0][1])
        
        def confirm_clear():
            film_title = film_cb.get()
            if not film_title:
                messagebox.showwarning("Attention", "Sélectionnez un film")
                return
            
            fid = film_map[film_title]
            
            # Compter les réservations
            self.cur.execute('''
                SELECT COUNT(*) FROM bookings 
                WHERE show_id IN (SELECT id FROM shows WHERE film_id = ?)
            ''', (fid,))
            count = self.cur.fetchone()[0]
            
            if count == 0:
                messagebox.showinfo("Info", f"Aucune réservation pour le film '{film_title}'")
                win.destroy()
                return
            
            if messagebox.askyesno("Confirmer", 
                                  f"Voulez-vous vraiment supprimer toutes les réservations ({count}) pour le film '{film_title}'?\n\n"
                                  "⚠️ Cette action est irréversible!"):
                # Supprimer les réservations
                self.cur.execute('''
                    DELETE FROM bookings 
                    WHERE show_id IN (SELECT id FROM shows WHERE film_id = ?)
                ''', (fid,))
                
                deleted = self.cur.rowcount
                self.conn.commit()
                
                # Rafraîchir l'affichage si nécessaire
                if hasattr(self, 'current_show_id'):
                    current_film_id = self.film_map.get(self.film_cb.get())
                    if current_film_id == fid:
                        self._load_seats_layout()
                
                messagebox.showinfo("✅ Succès", f"{deleted} réservations supprimées pour '{film_title}'")
                win.destroy()
        
        button_frame = tk.Frame(win, bg=BG)
        button_frame.pack(pady=20)
        
        tk.Button(button_frame, text="🗑️ Vider Réservations", command=confirm_clear,
                 bg=PREMIUM_BG, fg=FG, font=('Arial', 11, 'bold'),
                 padx=20, pady=8, cursor='hand2').pack(side=tk.LEFT, padx=10)
        
        tk.Button(button_frame, text="Annuler", command=win.destroy,
                 bg=BUTTON_BG, fg=FG, font=('Arial', 11),
                 padx=20, pady=8, cursor='hand2').pack(side=tk.LEFT, padx=10)

    # --- Reservation Page with Canvas ---
    def show_reservation_page(self):
        for w in self.content.winfo_children():
            w.destroy()
        
        frame = tk.Frame(self.content, bg=BG)
        frame.pack(fill=tk.BOTH, expand=True, padx=12, pady=12)

        left = tk.Frame(frame, bg=BG)
        left.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        right = tk.Frame(frame, bg=BG, width=380)
        right.pack(side=tk.RIGHT, fill=tk.Y, padx=(10, 0))

        # Title
        tk.Label(left, text="🎟️ Réservation de Billets", bg=BG, fg=ACCENT, 
                font=('Arial', 16, 'bold')).pack(anchor='w', pady=(0, 10))

        # Film and show selection
        select_frame = tk.Frame(left, bg=BG)
        select_frame.pack(fill=tk.X, pady=6)

        tk.Label(select_frame, text="Film:", bg=BG, fg=FG, font=('Arial', 11)).pack(side=tk.LEFT)
        
        # CHARGER LES FILMS CORRECTEMENT
        films = self.cur.execute("SELECT id, title FROM films ORDER BY title").fetchall()
        
        if not films:
            # Si pas de films, créer une liste vide et afficher un message
            self.film_map = {}
            film_values = ["Aucun film disponible"]
            messagebox.showwarning("Aucun film", "Aucun film n'est disponible. Veuillez en ajouter d'abord.")
        else:
            self.film_map = {f"{r[1]} (ID {r[0]})": r[0] for r in films}
            film_values = list(self.film_map.keys())
        
        self.film_cb = ttk.Combobox(select_frame, values=film_values, state='readonly', width=35)
        self.film_cb.pack(side=tk.LEFT, padx=6)
        self.film_cb.bind('<<ComboboxSelected>>', self._on_film_select)
        
        # Définir une valeur par défaut si des films existent
        if films:
            self.film_cb.set(film_values[0])
        
        # Ajouter le bouton "➕ Ajouter Film" (visible seulement pour admin)
        if self.user_role == 'admin':
            add_film_btn = tk.Button(select_frame, text="➕ Ajouter Film", 
                                   command=self._add_film_through_ui,
                                   bg=ACCENT, fg=BG, font=('Arial', 9, 'bold'),
                                   padx=10, pady=3, cursor='hand2')
            add_film_btn.pack(side=tk.LEFT, padx=6)

        tk.Label(select_frame, text="Séance:", bg=BG, fg=FG, font=('Arial', 11)).pack(side=tk.LEFT, padx=(20,0))
        self.show_cb = ttk.Combobox(select_frame, state='readonly', width=15)
        self.show_cb.pack(side=tk.LEFT, padx=6)
        self.show_cb.bind('<<ComboboxSelected>>', self._on_show_select)
        
        # Canvas for seats
        canvas_frame = tk.Frame(left, bg=BG)
        canvas_frame.pack(fill=tk.BOTH, expand=True, pady=10)
        
        self.canvas = tk.Canvas(canvas_frame, bg=PANEL, highlightthickness=1, highlightbackground=ACCENT)
        scrollbar = ttk.Scrollbar(canvas_frame, orient=tk.VERTICAL, command=self.canvas.yview)
        self.canvas.configure(yscrollcommand=scrollbar.set)
        
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        # Right panel - booking info
        tk.Label(right, text="Détails Réservation", bg=BG, fg=ACCENT, 
                font=('Arial', 14, 'bold')).pack(pady=(0, 15))

        # Selected seats
        tk.Label(right, text="Sièges sélectionnés:", bg=BG, fg=FG, 
                font=('Arial', 11, 'bold')).pack(anchor='w')
        self.seats_listbox = tk.Listbox(right, height=6, bg=PANEL, fg=FG, 
                                      font=('Arial', 10), selectmode=tk.SINGLE)
        self.seats_listbox.pack(fill=tk.X, pady=5)
        
        tk.Button(right, text="❌ Retirer siège", bg=PREMIUM_BG, fg=FG,
                 command=self._remove_seat, padx=10, pady=3).pack(pady=5)

        # Client info
        client_frame = tk.Frame(right, bg=BG)
        client_frame.pack(fill=tk.X, pady=10)
        
        tk.Label(client_frame, text="Informations Client", bg=BG, fg=ACCENT,
                font=('Arial', 12, 'bold')).pack(anchor='w', pady=(10, 5))

        tk.Label(client_frame, text="Nom:", bg=BG, fg=FG).pack(anchor='w')
        self.client_name = ttk.Entry(client_frame, width=30)
        self.client_name.pack(fill=tk.X, pady=2)
        self.client_name.bind('<KeyRelease>', lambda e: self._update_booking_button())

        tk.Label(client_frame, text="Téléphone:", bg=BG, fg=FG).pack(anchor='w', pady=(8,0))
        self.client_phone = ttk.Entry(client_frame, width=30)
        self.client_phone.pack(fill=tk.X, pady=2)
        self.client_phone.bind('<KeyRelease>', lambda e: self._update_booking_button())

        # Booking actions
        action_frame = tk.Frame(right, bg=BG)
        action_frame.pack(fill=tk.X, pady=15)
        
        self.book_btn = tk.Button(action_frame, text="🎟️ Réserver", bg=ACCENT, fg=BG,
                                 font=('Arial', 12, 'bold'), padx=20, pady=8,
                                 command=self._make_booking, state=tk.DISABLED)
        self.book_btn.pack(fill=tk.X)

        tk.Button(action_frame, text="🧹 Tout effacer", bg=BUTTON_BG, fg=FG,
                 command=self._clear_booking, padx=15, pady=5).pack(fill=tk.X, pady=5)

        # Status
        self.status_label = tk.Label(right, text="Sélectionnez une séance", bg=BG, fg=FG,
                                   font=('Arial', 10, 'italic'))
        self.status_label.pack(pady=10)

        # Initialize
        self.current_show_id = None
        self.selected_seats = []
        self.seat_rects = {}
        
        if films:
            self.film_cb.set(list(self.film_map.keys())[0])
            self._on_film_select()

    def _add_film_through_ui(self):
        """Ajouter un film directement depuis la page de réservation"""
        if self.user_role != 'admin':
            messagebox.showwarning("Accès refusé", "❌ Seul l'administrateur peut ajouter des films")
            return
        
        win = tk.Toplevel(self)
        win.title("Ajouter un film")
        win.geometry("450x400")  # Un peu plus grand
        win.configure(bg=BG)
        win.transient(self)
        win.grab_set()
        
        # Center window
        win.update_idletasks()
        x = (win.winfo_screenwidth() // 2) - (win.winfo_width() // 2)
        y = (win.winfo_screenheight() // 2) - (win.winfo_height() // 2)
        win.geometry(f"+{x}+{y}")
        
        tk.Label(win, text="➕ Ajouter un Nouveau Film", bg=BG, fg=ACCENT, 
                font=('Arial', 16, 'bold')).pack(pady=15)
        
        form_frame = tk.Frame(win, bg=BG)
        form_frame.pack(fill=tk.BOTH, expand=True, padx=30, pady=10)
        
        # Titre
        tk.Label(form_frame, text="Titre du film*:", bg=BG, fg=FG, 
                font=('Arial', 11)).pack(anchor='w', pady=(5, 2))
        title_entry = ttk.Entry(form_frame, width=40, font=('Arial', 11))
        title_entry.pack(fill=tk.X, pady=(0, 10))
        title_entry.focus()
        
        # Durée
        tk.Label(form_frame, text="Durée (minutes)*:", bg=BG, fg=FG, 
                font=('Arial', 11)).pack(anchor='w', pady=(5, 2))
        duration_entry = ttk.Entry(form_frame, width=40, font=('Arial', 11))
        duration_entry.pack(fill=tk.X, pady=(0, 10))
        duration_entry.insert(0, "120")  # Valeur par défaut
        
        # Description
        tk.Label(form_frame, text="Description:", bg=BG, fg=FG, 
                font=('Arial', 11)).pack(anchor='w', pady=(5, 2))
        desc_text = tk.Text(form_frame, width=40, height=4, bg=PANEL, fg=FG,
                           font=('Arial', 10))
        desc_text.pack(fill=tk.X, pady=(0, 10))
        
        # Informations sur les séances
        info_label = tk.Label(form_frame, 
                             text="💡 4 séances seront automatiquement créées\n(14:00, 17:30, 20:00, 22:30)",
                             bg=BG, fg=ACCENT, font=('Arial', 9, 'italic'))
        info_label.pack(pady=(5, 10))
        
        # Boutons d'action
        button_frame = tk.Frame(form_frame, bg=BG)
        button_frame.pack(fill=tk.X, pady=20)
        
        def save_and_close():
            title = title_entry.get().strip()
            if not title:
                messagebox.showwarning("Attention", "Le titre est requis")
                return
            
            try:
                duration = int(duration_entry.get()) if duration_entry.get().strip() else 120
                if duration <= 0:
                    messagebox.showwarning("Attention", "La durée doit être positive")
                    return
            except ValueError:
                messagebox.showerror("Erreur", "La durée doit être un nombre valide")
                return
            
            desc = desc_text.get("1.0", tk.END).strip()
            
            # Vérifier si le film existe déjà
            self.cur.execute("SELECT id FROM films WHERE title = ?", (title,))
            if self.cur.fetchone():
                messagebox.showwarning("Attention", f"Un film avec le titre '{title}' existe déjà")
                return
            
            try:
                # Ajouter le film
                self.cur.execute("INSERT INTO films (title, duration, description) VALUES (?, ?, ?)",
                                (title, duration, desc or None))
                film_id = self.cur.lastrowid
                
                # Ajouter des séances par défaut
                showtimes = ['14:00', '17:30', '20:00', '22:30']
                room = "A"  # Salle par défaut
                
                for showtime in showtimes:
                    self.cur.execute("INSERT INTO shows (film_id, showtime, room) VALUES (?, ?, ?)",
                                   (film_id, showtime, room))
                
                self.conn.commit()
                
                messagebox.showinfo("✅ Succès", f"Film '{title}' ajouté avec {len(showtimes)} séances par défaut")
                
                # Rafraîchir la liste des films dans la page de réservation
                if hasattr(self, 'film_cb'):
                    films = self.cur.execute("SELECT id, title FROM films ORDER BY title").fetchall()
                    self.film_map = {f"{r[1]} (ID {r[0]})": r[0] for r in films}
                    self.film_cb['values'] = list(self.film_map.keys())
                    self.film_cb.set(f"{title} (ID {film_id})")
                    self._on_film_select()
                
                win.destroy()
                
            except sqlite3.Error as e:
                messagebox.showerror("Erreur", f"Erreur lors de l'ajout du film: {e}")
        
        tk.Button(button_frame, text="💾 Enregistrer", command=save_and_close,
                 bg=ACCENT, fg=BG, font=('Arial', 11, 'bold'),
                 padx=25, pady=8, cursor='hand2').pack(side=tk.LEFT, padx=5)
        
        tk.Button(button_frame, text="Annuler", command=win.destroy,
                 bg=BUTTON_BG, fg=FG, font=('Arial', 11),
                 padx=25, pady=8, cursor='hand2').pack(side=tk.LEFT, padx=5)

    def _on_film_select(self, event=None):
        film_key = self.film_cb.get()
        if not film_key or film_key == "Aucun film disponible":
            # Effacer les séances si aucun film sélectionné
            self.show_cb['values'] = []
            self.show_cb.set('')
            self.current_show_id = None
            self._clear_canvas()
            return
        
        # Récupérer l'ID du film
        fid = self.film_map.get(film_key)
        if not fid:
            return
        
        # Récupérer les séances pour ce film
        shows = self.cur.execute(
            "SELECT id, showtime, room FROM shows WHERE film_id=? ORDER BY showtime", 
            (fid,)
        ).fetchall()
        
        if shows:
            show_values = [f"{r[1]} - Salle {r[2]}" for r in shows]
            self.show_map = {f"{r[1]} - Salle {r[2]}": r[0] for r in shows}
            
            self.show_cb['values'] = show_values
            self.show_cb.set(show_values[0])
            self._on_show_select()
        else:
            # Pas de séances pour ce film
            self.show_cb['values'] = ["Aucune séance disponible"]
            self.show_cb.set('')
            self.current_show_id = None
            self._clear_canvas()
            messagebox.showinfo("Info", f"Aucune séance n'est programmée pour '{film_key}'")

    def _on_show_select(self, event=None):
        show_key = self.show_cb.get()
        if not show_key or show_key == "Aucune séance disponible":
            return
        
        self.current_show_id = self.show_map.get(show_key)
        if self.current_show_id:
            self._load_seats_layout()

    def _load_seats_layout(self):
        self._clear_canvas()
        self.selected_seats.clear()
        self.seats_listbox.delete(0, tk.END)
        self._update_booking_button()
        
        if not self.current_show_id:
            return

        # Get booked seats for this show
        booked = self.cur.execute(
            "SELECT row, col FROM bookings WHERE show_id=?", 
            (self.current_show_id,)
        ).fetchall()
        booked_set = {(r[0], r[1]) for r in booked}

        # Create seats layout (8 rows x 10 columns)
        rows, cols = 8, 10
        seat_width, seat_height = 35, 35
        spacing = 10
        start_x, start_y = 50, 50
        
        # Screen at top
        screen_width = cols * (seat_width + spacing)
        self.canvas.create_rectangle(
            start_x - 20, start_y - 30, 
            start_x + screen_width - spacing, start_y - 10,
            fill=ACCENT, outline=ACCENT
        )
        self.canvas.create_text(
            start_x + screen_width//2 - 10, start_y - 20,
            text="ÉCRAN", fill=BG, font=('Arial', 10, 'bold')
        )

        # Create seats
        self.seat_rects = {}
        for row in range(rows):
            for col in range(cols):
                x1 = start_x + col * (seat_width + spacing)
                y1 = start_y + row * (seat_height + spacing)
                x2 = x1 + seat_width
                y2 = y1 + seat_height
                
                seat_id = f"{chr(65+row)}{col+1}"  # A1, A2, etc.
                is_booked = (row, col) in booked_set
                
                # Premium seats (first 2 rows)
                is_premium = row < 2
                
                if is_booked:
                    color = DISABLED_BG
                    state = 'booked'
                elif is_premium:
                    color = PREMIUM_BG
                    state = 'available'
                else:
                    color = AVAILABLE_BG
                    state = 'available'
                
                rect = self.canvas.create_rectangle(
                    x1, y1, x2, y2, 
                    fill=color, outline=FG, width=1,
                    tags=('seat', f'row_{row}', f'col_{col}')
                )
                
                # Seat label
                self.canvas.create_text(
                    (x1+x2)//2, (y1+y2)//2,
                    text=seat_id, fill=FG, font=('Arial', 8, 'bold')
                )
                
                self.seat_rects[rect] = {
                    'row': row, 
                    'col': col, 
                    'seat_id': seat_id,
                    'state': state,
                    'is_premium': is_premium
                }
                
                if state == 'available':
                    self.canvas.tag_bind(rect, '<Button-1>', 
                                       lambda e, r=rect: self._on_seat_click(r))
                    self.canvas.tag_bind(rect, '<Enter>', 
                                       lambda e, r=rect: self._on_seat_enter(r))
                    self.canvas.tag_bind(rect, '<Leave>', 
                                       lambda e, r=rect: self._on_seat_leave(r))

        # Legend
        legend_y = start_y + rows * (seat_height + spacing) + 20
        legend_items = [
            ("Disponible", AVAILABLE_BG),
            ("Premium", PREMIUM_BG),
            ("Occupé", DISABLED_BG),
            ("Sélectionné", SELECTED_BG)
        ]
        
        for i, (text, color) in enumerate(legend_items):
            x = start_x + i * 120
            self.canvas.create_rectangle(x, legend_y, x+20, legend_y+20, fill=color, outline=FG)
            self.canvas.create_text(x+40, legend_y+10, text=text, fill=FG, font=('Arial', 9), anchor='w')

        # Update canvas scroll region
        total_height = legend_y + 50
        self.canvas.configure(scrollregion=(0, 0, start_x + cols * (seat_width + spacing), total_height))
        
        # Update status
        film_key = self.film_cb.get()
        show_key = self.show_cb.get()
        self.status_label.config(text=f"{len(booked_set)} sièges occupés - Cliquez pour sélectionner")
        
        # DEBUG: Afficher les infos
        print(f"Film sélectionné: {film_key}")
        print(f"Séance sélectionnée: {show_key}")
        print(f"ID Séance: {self.current_show_id}")
        print(f"Sièges occupés: {len(booked_set)}")

    def _clear_canvas(self):
        self.canvas.delete('all')
        self.seat_rects.clear()

    def _on_seat_click(self, rect_id):
        seat_info = self.seat_rects[rect_id]
        seat_id = seat_info['seat_id']
        
        if seat_id in self.selected_seats:
            # Deselect
            self.selected_seats.remove(seat_id)
            self.canvas.itemconfig(rect_id, fill=AVAILABLE_BG if not seat_info['is_premium'] else PREMIUM_BG)
        else:
            # Select
            self.selected_seats.append(seat_id)
            self.canvas.itemconfig(rect_id, fill=SELECTED_BG)
        
        # Update listbox
        self.seats_listbox.delete(0, tk.END)
        for seat in self.selected_seats:
            self.seats_listbox.insert(tk.END, seat)
        
        self._update_booking_button()

    def _on_seat_enter(self, rect_id):
        if self.seat_rects[rect_id]['seat_id'] not in self.selected_seats:
            self.canvas.itemconfig(rect_id, fill=HOVER_BG)

    def _on_seat_leave(self, rect_id):
        seat_info = self.seat_rects[rect_id]
        if seat_info['seat_id'] not in self.selected_seats:
            self.canvas.itemconfig(rect_id, fill=PREMIUM_BG if seat_info['is_premium'] else AVAILABLE_BG)

    def _remove_seat(self):
        selection = self.seats_listbox.curselection()
        if not selection:
            messagebox.showwarning("Attention", "Sélectionnez un siège à retirer")
            return
        
        seat_id = self.seats_listbox.get(selection[0])
        self.selected_seats.remove(seat_id)
        
        # Find and update the rectangle
        for rect_id, info in self.seat_rects.items():
            if info['seat_id'] == seat_id:
                self.canvas.itemconfig(rect_id, fill=PREMIUM_BG if info['is_premium'] else AVAILABLE_BG)
                break
        
        self.seats_listbox.delete(selection[0])
        self._update_booking_button()

    def _update_booking_button(self):
        has_seats = len(self.selected_seats) > 0
        has_client = self.client_name.get().strip() and self.client_phone.get().strip()
        
        if has_seats and has_client and self.current_show_id:
            self.book_btn.config(state=tk.NORMAL, text=f"🎟️ Réserver ({len(self.selected_seats)} sièges)")
        else:
            self.book_btn.config(state=tk.DISABLED, text="🎟️ Réserver")
            
        # Update status
        if not self.current_show_id:
            status = "Sélectionnez une séance"
        elif not has_seats:
            status = "Sélectionnez au moins un siège"
        elif not has_client:
            status = "Remplissez les informations client"
        else:
            premium_count = sum(1 for seat in self.selected_seats if seat[0] in ['A', 'B'])
            normal_count = len(self.selected_seats) - premium_count
            premium_price = premium_count * 15
            normal_price = normal_count * 10
            total = premium_price + normal_price
            status = f"Total: {total}€ (Premium: {premium_count}x15€, Normal: {normal_count}x10€)"
        
        self.status_label.config(text=status)

    def _make_booking(self):
        if not self.current_show_id or not self.selected_seats:
            messagebox.showwarning("Attention", "Sélection invalide")
            return
        
        client_name = self.client_name.get().strip()
        client_phone = self.client_phone.get().strip()
        
        if not client_name or not client_phone:
            messagebox.showwarning("Attention", "Remplissez tous les champs client")
            return

        try:
            # Convert seat IDs back to row/col
            for seat_id in self.selected_seats:
                row = ord(seat_id[0]) - 65  # A->0, B->1, etc.
                col = int(seat_id[1:]) - 1
                
                self.cur.execute(
                    "INSERT INTO bookings (show_id, row, col, client_name, client_phone, booked_at) VALUES (?, ?, ?, ?, ?, ?)",
                    (self.current_show_id, row, col, client_name, client_phone, datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
                )
            
            self.conn.commit()
            
            # Generate receipt
            receipt = self._generate_receipt(client_name, client_phone)
            messagebox.showinfo("✅ Réservation confirmée!", 
                              f"Réservation effectuée avec succès!\n\n{receipt}")
            
            self._clear_booking()
            self._load_seats_layout()  # Refresh to show booked seats
            
        except sqlite3.Error as e:
            messagebox.showerror("Erreur", f"Erreur lors de la réservation: {e}")

    def _generate_receipt(self, client_name, client_phone):
        # Get show details
        self.cur.execute('''
            SELECT f.title, s.showtime, s.room 
            FROM shows s 
            JOIN films f ON s.film_id = f.id 
            WHERE s.id = ?
        ''', (self.current_show_id,))
        result = self.cur.fetchone()
        if result:
            film_title, showtime, room = result
        else:
            film_title, showtime, room = "Inconnu", "Inconnu", "Inconnu"
        
        # Calculate prices
        premium_count = sum(1 for seat in self.selected_seats if seat[0] in ['A', 'B'])
        normal_count = len(self.selected_seats) - premium_count
        premium_price = premium_count * 15
        normal_price = normal_count * 10
        total = premium_price + normal_price
        
        receipt = f"""
🎫 LENSARC CINEMA - RECU DE RESERVATION
{'='*40}
Client: {client_name}
Téléphone: {client_phone}
Film: {film_title}
Séance: {showtime} - Salle {room}
Sièges: {', '.join(self.selected_seats)}
{'='*40}
DÉTAIL DU PRIX:
- Sièges Premium ({premium_count} x 15dt): {premium_price}dt
- Sièges Normal ({normal_count} x 10dt): {normal_price}dt
TOTAL: {total}dt
{'='*40}
Merci pour votre réservation !
        """
        return receipt

    def _clear_booking(self):
        self.selected_seats.clear()
        self.seats_listbox.delete(0, tk.END)
        self.client_name.delete(0, tk.END)
        self.client_phone.delete(0, tk.END)
        self._update_booking_button()
        self._load_seats_layout()  # Refresh to clear selections

    # --- Statistics Page with Matplotlib Graphs ---
    def show_statistics(self):
        for w in self.content.winfo_children():
            w.destroy()
        
        # Main container avec scrollbar
        main_container = tk.Frame(self.content, bg=BG)
        main_container.pack(fill=tk.BOTH, expand=True)
        
        # Canvas pour scroll
        canvas = tk.Canvas(main_container, bg=BG, highlightthickness=0)
        scrollbar = ttk.Scrollbar(main_container, orient=tk.VERTICAL, command=canvas.yview)
        scrollable_frame = tk.Frame(canvas, bg=BG)
        
        scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )
        
        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        
        # Titre principal
        tk.Label(scrollable_frame, text="📈 Statistiques Avancées", bg=BG, fg=ACCENT, 
                font=('Arial', 18, 'bold')).pack(anchor='w', pady=(15, 10), padx=15)
        
        # Get data
        query = '''
            SELECT f.title, s.showtime, s.room, b.client_name, b.booked_at,
                   b.row, b.col, f.duration
            FROM bookings b
            JOIN shows s ON b.show_id = s.id
            JOIN films f ON s.film_id = f.id
        '''
        
        try:
            df = pd.read_sql_query(query, self.conn)
            
            if df.empty:
                tk.Label(scrollable_frame, text="Aucune donnée de réservation disponible", 
                        bg=BG, fg=FG, font=('Arial', 12)).pack(pady=50)
                return
            
            # Section 1: Statistiques textuelles
            stats_frame = tk.LabelFrame(scrollable_frame, text="📊 Statistiques Générales", 
                                       bg=BG, fg=ACCENT, font=('Arial', 12, 'bold'),
                                       padx=15, pady=15)
            stats_frame.pack(fill=tk.X, padx=15, pady=10)
            
            stats_text = tk.Text(stats_frame, bg=PANEL, fg=FG, font=('Arial', 10), 
                               height=12, wrap=tk.WORD)
            scrollbar_text = ttk.Scrollbar(stats_frame, orient=tk.VERTICAL, command=stats_text.yview)
            stats_text.configure(yscrollcommand=scrollbar_text.set)
            
            scrollbar_text.pack(side=tk.RIGHT, fill=tk.Y)
            stats_text.pack(fill=tk.BOTH, expand=True)
            
            # Générer le rapport textuel
            report = "📊 RAPPORT STATISTIQUES - LENSARC CINEMA\n"
            report += "="*50 + "\n\n"
            
            # Basic stats
            total_bookings = len(df)
            report += f"📈 Réservations totales: {total_bookings}\n"
            report += f"🎟️ Sièges total réservés: {total_bookings}\n"  # Une réservation = un siège
            
            # Date range
            if not df['booked_at'].empty:
                dates = pd.to_datetime(df['booked_at'])
                report += f"📅 Période: {dates.min().strftime('%d/%m/%Y')} au {dates.max().strftime('%d/%m/%Y')}\n\n"
            
            # Films popularity
            film_stats = df['title'].value_counts()
            report += "🎬 POPULARITÉ DES FILMS:\n"
            report += "-"*40 + "\n"
            for film, count in film_stats.head(10).items():
                report += f"• {film}: {count} réservations\n"
            report += "\n"
            
            # Time analysis
            df['booked_hour'] = pd.to_datetime(df['booked_at']).dt.hour
            hour_stats = df['booked_hour'].value_counts().sort_index()
            
            report += "🕒 RÉSERVATIONS PAR HEURE DE LA JOURNÉE:\n"
            report += "-"*40 + "\n"
            for hour in range(0, 24):
                count = hour_stats.get(hour, 0)
                report += f"• {hour:02d}h00: {count} réservations\n"
            report += "\n"
            
            # Room utilization
            room_stats = df['room'].value_counts()
            report += "🏢 UTILISATION DES SALLES:\n"
            report += "-"*40 + "\n"
            for room, count in room_stats.items():
                report += f"• Salle {room}: {count} réservations\n"
            
            stats_text.insert(tk.END, report)
            stats_text.config(state=tk.DISABLED)
            
            # Section 2: Graphiques
            graphs_frame = tk.LabelFrame(scrollable_frame, text="📈 Graphiques", 
                                        bg=BG, fg=ACCENT, font=('Arial', 12, 'bold'),
                                        padx=15, pady=15)
            graphs_frame.pack(fill=tk.BOTH, expand=True, padx=15, pady=10)
            
            # Créer une figure avec plusieurs sous-graphiques
            fig = Figure(figsize=(12, 10), dpi=100)
            fig.patch.set_facecolor('#1c1c1c')  # Couleur de fond sombre
            
            # Graphique 1: Popularité des films (Bar chart)
            ax1 = fig.add_subplot(221)
            top_films = film_stats.head(8)  # Top 8 films
            colors = ['#d4af37', '#ffd700', '#c9b037', '#b39629', '#9d7c1b', '#87630d', '#714a00', '#5b3100']
            bars = ax1.bar(range(len(top_films)), top_films.values, color=colors)
            ax1.set_title('Top Films par Réservations', color='white', fontweight='bold')
            ax1.set_xlabel('Films', color='white')
            ax1.set_ylabel('Nombre de Réservations', color='white')
            ax1.set_xticks(range(len(top_films)))
            ax1.set_xticklabels([f[:15] + '...' if len(f) > 15 else f for f in top_films.index], 
                               rotation=45, ha='right', color='white')
            ax1.tick_params(colors='white')
            ax1.set_facecolor('#2b2b2b')
            
            # Ajouter les valeurs sur les barres
            for bar, value in zip(bars, top_films.values):
                ax1.text(bar.get_x() + bar.get_width()/2, bar.get_height(), 
                        str(value), ha='center', va='bottom', color='white', fontweight='bold')
            
            # Graphique 2: Réservations par heure (Courbe)
            ax2 = fig.add_subplot(222)
            hours = list(range(24))
            counts = [hour_stats.get(hour, 0) for hour in hours]
            
            ax2.plot(hours, counts, 'o-', color='#d4af37', linewidth=2, markersize=6, markerfacecolor='white')
            ax2.fill_between(hours, counts, color='#d4af37', alpha=0.3)
            ax2.set_title('Réservations par Heure (Courbe)', color='white', fontweight='bold')
            ax2.set_xlabel('Heure de la journée', color='white')
            ax2.set_ylabel('Nombre de Réservations', color='white')
            ax2.set_xlim(0, 23)
            ax2.set_ylim(0, max(counts) * 1.2 if max(counts) > 0 else 5)
            ax2.set_xticks(range(0, 24, 2))
            ax2.grid(True, alpha=0.3, color='white')
            ax2.tick_params(colors='white')
            ax2.set_facecolor('#2b2b2b')
            
            # Ajouter les valeurs aux points
            for hour, count in zip(hours, counts):
                if count > 0:
                    ax2.text(hour, count + max(counts)*0.05, str(count), 
                            ha='center', va='bottom', color='white', fontsize=8)
            
            # Graphique 3: Utilisation des salles (Pie chart)
            ax3 = fig.add_subplot(223)
            room_labels = room_stats.index
            room_values = room_stats.values
            colors_rooms = ['#d4af37', '#ffd700', '#c9b037', '#b39629']
            
            if len(room_values) > 0:
                wedges, texts, autotexts = ax3.pie(room_values, labels=room_labels, autopct='%1.1f%%',
                                                  colors=colors_rooms[:len(room_values)], 
                                                  startangle=90, textprops={'color': 'white'})
                ax3.set_title('Répartition par Salle', color='white', fontweight='bold')
                
                # Style les pourcentages
                for autotext in autotexts:
                    autotext.set_color('black')
                    autotext.set_fontweight('bold')
            else:
                ax3.text(0.5, 0.5, 'Pas de données\nde salles', 
                        ha='center', va='center', color='white', fontsize=12)
            
            # Graphique 4: Évolution temporelle (Line chart)
            ax4 = fig.add_subplot(224)
            
            # Grouper par date
            df['booked_date'] = pd.to_datetime(df['booked_at']).dt.date
            daily_stats = df['booked_date'].value_counts().sort_index()
            
            if len(daily_stats) > 1:
                ax4.plot(daily_stats.index, daily_stats.values, 's-', color='#8b0000', 
                        linewidth=2, markersize=6, markerfacecolor='white')
                ax4.fill_between(daily_stats.index, daily_stats.values, color='#8b0000', alpha=0.3)
                ax4.set_title('Évolution Journalière', color='white', fontweight='bold')
                ax4.set_xlabel('Date', color='white')
                ax4.set_ylabel('Réservations par jour', color='white')
                ax4.tick_params(axis='x', rotation=45, colors='white')
                ax4.tick_params(axis='y', colors='white')
                ax4.grid(True, alpha=0.3, color='white')
                ax4.set_facecolor('#2b2b2b')
                
                # Formater les dates
                if len(daily_stats) > 7:
                    # Montrer seulement certaines dates si trop nombreuses
                    step = max(1, len(daily_stats) // 7)
                    ax4.set_xticks(daily_stats.index[::step])
                    ax4.set_xticklabels([d.strftime('%d/%m') for d in daily_stats.index[::step]])
            else:
                ax4.text(0.5, 0.5, 'Pas assez de données\npour l\'évolution', 
                        ha='center', va='center', color='white', fontsize=12)
            
            # Ajuster l'espacement
            fig.tight_layout(pad=3.0)
            
            # Intégrer le graphique dans Tkinter
            canvas_graph = FigureCanvasTkAgg(fig, graphs_frame)
            canvas_graph.draw()
            canvas_graph.get_tk_widget().pack(fill=tk.BOTH, expand=True)
            
            # Bouton d'export
            export_frame = tk.Frame(scrollable_frame, bg=BG)
            export_frame.pack(pady=10, padx=15)
            
            tk.Button(export_frame, text="📊 Exporter Graphiques (PNG)", 
                     command=lambda: self._export_graphs(fig),
                     bg=ACCENT, fg=BG, font=('Arial', 10, 'bold'),
                     padx=15, pady=8, cursor='hand2').pack(side=tk.LEFT, padx=5)
            
            tk.Button(export_frame, text="📄 Exporter Données (CSV)", 
                     command=lambda: self._export_stats_csv(df),
                     bg=BUTTON_BG, fg=FG, font=('Arial', 10),
                     padx=15, pady=8, cursor='hand2').pack(side=tk.LEFT, padx=5)
            
        except Exception as e:
            messagebox.showerror("Erreur", f"Erreur lors du chargement des statistiques: {str(e)}")
            print(f"Erreur détaillée: {e}")

    def _export_graphs(self, fig):
        """Exporter les graphiques au format PNG"""
        try:
            filename = filedialog.asksaveasfilename(
                defaultextension=".png",
                filetypes=[("PNG files", "*.png"), ("All files", "*.*")],
                title="Exporter les graphiques"
            )
            
            if filename:
                fig.savefig(filename, dpi=150, facecolor='#1c1c1c', bbox_inches='tight')
                messagebox.showinfo("✅ Succès", f"Graphiques exportés vers:\n{filename}")
        except Exception as e:
            messagebox.showerror("Erreur", f"Erreur lors de l'export: {e}")

    def _export_stats_csv(self, df):
        """Exporter les données statistiques au format CSV"""
        try:
            filename = filedialog.asksaveasfilename(
                defaultextension=".csv",
                filetypes=[("CSV files", "*.csv"), ("All files", "*.*")],
                title="Exporter les données statistiques"
            )
            
            if filename:
                df.to_csv(filename, index=False, encoding='utf-8')
                messagebox.showinfo("✅ Succès", f"Données exportées vers:\n{filename}")
        except Exception as e:
            messagebox.showerror("Erreur", f"Erreur lors de l'export CSV: {e}")

    # --- Manage Films ---
    def show_manage_films(self):
        if self.user_role != 'admin':
            messagebox.showwarning("Accès refusé", "❌ Cette fonctionnalité est réservée à l'administrateur")
            return
            
        for w in self.content.winfo_children():
            w.destroy()
        frm = tk.Frame(self.content, bg=BG)
        frm.pack(fill=tk.BOTH, expand=True, padx=12, pady=12)

        top = tk.Frame(frm, bg=BG)
        top.pack(fill=tk.X, pady=(0, 10))
        
        tk.Label(top, text="🎬 Gérer Films", bg=BG, fg=ACCENT, 
                font=('Arial', 16, 'bold')).pack(side=tk.LEFT)
        
        tk.Button(top, text="➕ Ajouter film", bg=ACCENT, fg=BG, 
                 font=('Arial', 10, 'bold'), command=self._add_film,
                 padx=15, pady=5, cursor='hand2').pack(side=tk.RIGHT)

        # list with style
        style = ttk.Style()
        style.theme_use('clam')
        style.configure("Treeview", background=PANEL, foreground=FG, 
                       fieldbackground=PANEL, borderwidth=0)
        style.configure("Treeview.Heading", background=BUTTON_BG, foreground=ACCENT,
                       font=('Arial', 10, 'bold'))
        style.map('Treeview', background=[('selected', ACCENT)])

        cols = ("id", "title", "duration", "description")
        tree = ttk.Treeview(frm, columns=cols, show='headings', height=18)
        tree.heading("id", text="ID")
        tree.heading("title", text="Titre")
        tree.heading("duration", text="Durée (min)")
        tree.heading("description", text="Description")
        
        tree.column("id", width=50, anchor='center')
        tree.column("title", width=250, anchor='w')
        tree.column("duration", width=100, anchor='center')
        tree.column("description", width=400, anchor='w')
        
        # Scrollbar
        scrollbar = ttk.Scrollbar(frm, orient=tk.VERTICAL, command=tree.yview)
        tree.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        tree.pack(fill=tk.BOTH, expand=True, pady=10)

        # actions
        action_frame = tk.Frame(frm, bg=BG)
        action_frame.pack(pady=10)
        
        tk.Button(action_frame, text="🗑️ Supprimer", bg=PREMIUM_BG, fg=FG, 
                 command=lambda: self._delete_film(tree), padx=15, pady=5,
                 cursor='hand2').pack(side=tk.LEFT, padx=6)
        
        tk.Button(action_frame, text="✏️ Modifier", bg=BUTTON_BG, fg=FG, 
                 command=lambda: self._edit_film(tree), padx=15, pady=5,
                 cursor='hand2').pack(side=tk.LEFT, padx=6)
        
        tk.Button(action_frame, text="🔄 Rafraîchir", bg=BUTTON_BG, fg=FG, 
                 command=lambda: self._load_films(tree), padx=15, pady=5,
                 cursor='hand2').pack(side=tk.LEFT, padx=6)

        self._load_films(tree)

    def _load_films(self, tree):
        for i in tree.get_children():
            tree.delete(i)
        self.cur.execute("SELECT id, title, duration, description FROM films ORDER BY title")
        for row in self.cur.fetchall():
            tree.insert('', tk.END, values=row)

    def _add_film(self):
        if self.user_role != 'admin':
            messagebox.showwarning("Accès refusé", "❌ Cette fonctionnalité est réservée à l'administrateur")
            return
            
        win = tk.Toplevel(self)
        win.title("Ajouter un film")
        win.geometry("400x300")
        win.configure(bg=BG)
        win.transient(self)
        win.grab_set()
        
        tk.Label(win, text="➕ Nouveau Film", bg=BG, fg=ACCENT, 
                font=('Arial', 14, 'bold')).pack(pady=10)
        
        # Title
        tk.Label(win, text="Titre du film:", bg=BG, fg=FG).pack(pady=(10, 2), anchor='w', padx=20)
        title_entry = ttk.Entry(win, width=40)
        title_entry.pack(padx=20)
        title_entry.focus()
        
        # Duration
        tk.Label(win, text="Durée (minutes):", bg=BG, fg=FG).pack(pady=(10, 2), anchor='w', padx=20)
        duration_entry = ttk.Entry(win, width=40)
        duration_entry.pack(padx=20)
        
        # Description
        tk.Label(win, text="Description:", bg=BG, fg=FG).pack(pady=(10, 2), anchor='w', padx=20)
        desc_text = tk.Text(win, width=40, height=4, bg=PANEL, fg=FG)
        desc_text.pack(padx=20)
        
        def save_film():
            title = title_entry.get().strip()
            if not title:
                messagebox.showwarning("Attention", "Le titre est requis")
                return
            
            try:
                duration = int(duration_entry.get()) if duration_entry.get().strip() else None
            except ValueError:
                messagebox.showerror("Erreur", "La durée doit être un nombre")
                return
            
            desc = desc_text.get("1.0", tk.END).strip()
            
            self.cur.execute("INSERT INTO films (title, duration, description) VALUES (?, ?, ?)",
                           (title, duration, desc or None))
            self.conn.commit()
            messagebox.showinfo("✅ Succès", "Film ajouté avec succès")
            win.destroy()
            
        tk.Button(win, text="💾 Enregistrer", command=save_film, bg=ACCENT, fg=BG,
                 font=('Arial', 10, 'bold'), padx=20, pady=5).pack(pady=15)

    def _delete_film(self, tree):
        if self.user_role != 'admin':
            messagebox.showwarning("Accès refusé", "❌ Cette fonctionnalité est réservée à l'administrateur")
            return
            
        sel = tree.selection()
        if not sel:
            messagebox.showwarning("Attention", "Sélectionnez un film à supprimer")
            return
        
        vals = tree.item(sel[0])['values']
        fid = vals[0]
        title = vals[1]
        
        if messagebox.askyesno("Confirmer", 
                              f"Supprimer le film '{title}'?\n\n⚠️ Cela supprimera aussi toutes les séances et réservations associées."):
            self.cur.execute("DELETE FROM bookings WHERE show_id IN (SELECT id FROM shows WHERE film_id = ?)", (fid,))
            self.cur.execute("DELETE FROM shows WHERE film_id = ?", (fid,))
            self.cur.execute("DELETE FROM films WHERE id = ?", (fid,))
            self.conn.commit()
            self._load_films(tree)
            messagebox.showinfo("✅ Succès", "Film supprimé")

    def _edit_film(self, tree):
        if self.user_role != 'admin':
            messagebox.showwarning("Accès refusé", "❌ Cette fonctionnalité est réservée à l'administrateur")
            return
            
        sel = tree.selection()
        if not sel:
            messagebox.showwarning("Attention", "Sélectionnez un film à modifier")
            return
        
        vals = tree.item(sel[0])['values']
        fid = vals[0]
        
        win = tk.Toplevel(self)
        win.title("Modifier le film")
        win.geometry("400x300")
        win.configure(bg=BG)
        win.transient(self)
        win.grab_set()
        
        tk.Label(win, text="✏️ Modifier Film", bg=BG, fg=ACCENT, 
                font=('Arial', 14, 'bold')).pack(pady=10)
        
        # Title
        tk.Label(win, text="Titre du film:", bg=BG, fg=FG).pack(pady=(10, 2), anchor='w', padx=20)
        title_entry = ttk.Entry(win, width=40)
        title_entry.insert(0, vals[1])
        title_entry.pack(padx=20)
        
        # Duration
        tk.Label(win, text="Durée (minutes):", bg=BG, fg=FG).pack(pady=(10, 2), anchor='w', padx=20)
        duration_entry = ttk.Entry(win, width=40)
        if vals[2]:
            duration_entry.insert(0, str(vals[2]))
        duration_entry.pack(padx=20)
        
        # Description
        tk.Label(win, text="Description:", bg=BG, fg=FG).pack(pady=(10, 2), anchor='w', padx=20)
        desc_text = tk.Text(win, width=40, height=4, bg=PANEL, fg=FG)
        if vals[3]:
            desc_text.insert("1.0", vals[3])
        desc_text.pack(padx=20)
        
        def update_film():
            title = title_entry.get().strip()
            if not title:
                messagebox.showwarning("Attention", "Le titre est requis")
                return
            
            try:
                duration = int(duration_entry.get()) if duration_entry.get().strip() else None
            except ValueError:
                messagebox.showerror("Erreur", "La durée doit être un nombre")
                return
            
            desc = desc_text.get("1.0", tk.END).strip()
            
            self.cur.execute("UPDATE films SET title=?, duration=?, description=? WHERE id=?",
                           (title, duration, desc or None, fid))
            self.conn.commit()
            messagebox.showinfo("✅ Succès", "Film modifié")
            win.destroy()
            self._load_films(tree)
        
        tk.Button(win, text="💾 Enregistrer", command=update_film, bg=ACCENT, fg=BG,
                 font=('Arial', 10, 'bold'), padx=20, pady=5).pack(pady=15)

    # --- Manage Shows (séances) ---
    def show_manage_shows(self):
        if self.user_role != 'admin':
            messagebox.showwarning("Accès refusé", "❌ Cette fonctionnalité est réservée à l'administrateur")
            return
            
        for w in self.content.winfo_children():
            w.destroy()
        frm = tk.Frame(self.content, bg=BG)
        frm.pack(fill=tk.BOTH, expand=True, padx=12, pady=12)

        tk.Label(frm, text="🎞️ Gérer Séances", bg=BG, fg=ACCENT, 
                font=('Arial', 16, 'bold')).pack(anchor='w', pady=(0, 10))

        # top: choose film
        top = tk.Frame(frm, bg=BG)
        top.pack(fill=tk.X, pady=6)
        
        tk.Label(top, text="Film:", bg=BG, fg=FG, font=('Arial', 11)).pack(side=tk.LEFT)
        films = self.cur.execute("SELECT id, title FROM films ORDER BY title").fetchall()
        film_map = {f"{r[1]} (ID {r[0]})": r[0] for r in films}
        cb = ttk.Combobox(top, values=list(film_map.keys()), state='readonly', width=40)
        cb.pack(side=tk.LEFT, padx=6)

        # Treeview for shows
        cols = ("id", "showtime", "room")
        listbox = ttk.Treeview(frm, columns=cols, show='headings', height=15)
        listbox.heading('id', text='ID')
        listbox.heading('showtime', text='Heure')
        listbox.heading('room', text='Salle')
        
        listbox.column('id', width=80, anchor='center')
        listbox.column('showtime', width=150, anchor='center')
        listbox.column('room', width=100, anchor='center')
        
        scrollbar = ttk.Scrollbar(frm, orient=tk.VERTICAL, command=listbox.yview)
        listbox.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        listbox.pack(fill=tk.BOTH, expand=True, pady=8)

        btnframe = tk.Frame(frm, bg=BG)
        btnframe.pack(pady=10)
        
        tk.Button(btnframe, text="➕ Ajouter séance", bg=ACCENT, fg=BG, 
                 command=lambda: self._add_show(cb, film_map, listbox),
                 padx=15, pady=5, cursor='hand2').pack(side=tk.LEFT, padx=6)
        
        tk.Button(btnframe, text="🗑️ Supprimer", bg=PREMIUM_BG, fg=FG, 
                 command=lambda: self._delete_show(listbox),
                 padx=15, pady=5, cursor='hand2').pack(side=tk.LEFT, padx=6)
        
        tk.Button(btnframe, text="🔄 Rafraîchir", bg=BUTTON_BG, fg=FG, 
                 command=lambda: self._load_shows(cb, film_map, listbox),
                 padx=15, pady=5, cursor='hand2').pack(side=tk.LEFT, padx=6)

        # Bind selection change
        def on_film_change(event):
            self._load_shows(cb, film_map, listbox)
        cb.bind('<<ComboboxSelected>>', on_film_change)

        # load initial
        if films:
            cb.set(list(film_map.keys())[0])
            self._load_shows(cb, film_map, listbox)

    def _load_shows(self, cb, film_map, tree):
        for i in tree.get_children():
            tree.delete(i)
        sel = cb.get()
        if not sel:
            return
        fid = film_map[sel]
        rows = self.cur.execute("SELECT id, showtime, room FROM shows WHERE film_id=? ORDER BY showtime", 
                               (fid,)).fetchall()
        for r in rows:
            tree.insert('', tk.END, values=r)

    def _add_show(self, cb, film_map, tree):
        if self.user_role != 'admin':
            messagebox.showwarning("Accès refusé", "❌ Cette fonctionnalité est réservée à l'administrateur")
            return
            
        sel = cb.get()
        if not sel:
            messagebox.showwarning("Attention", "Sélectionnez un film d'abord")
            return
        fid = film_map[sel]
        
        win = tk.Toplevel(self)
        win.title("Ajouter une séance")
        win.geometry("350x200")
        win.configure(bg=BG)
        win.transient(self)
        win.grab_set()
        
        tk.Label(win, text="➕ Nouvelle Séance", bg=BG, fg=ACCENT, 
                font=('Arial', 14, 'bold')).pack(pady=10)
        
        tk.Label(win, text="Heure (HH:MM):", bg=BG, fg=FG).pack(pady=(10, 2), anchor='w', padx=20)
        time_entry = ttk.Entry(win, width=30)
        time_entry.insert(0, "20:00")
        time_entry.pack(padx=20)
        time_entry.focus()
        
        tk.Label(win, text="Salle:", bg=BG, fg=FG).pack(pady=(10, 2), anchor='w', padx=20)
        room_cb = ttk.Combobox(win, values=["A", "B", "C", "IMAX"], state='readonly', width=28)
        room_cb.set("A")
        room_cb.pack(padx=20)
        
        def save_show():
            st = time_entry.get().strip()
            room = room_cb.get()
            if not st:
                messagebox.showwarning("Attention", "L'heure est requise")
                return
            
            self.cur.execute("INSERT INTO shows (film_id, showtime, room) VALUES (?, ?, ?)", 
                           (fid, st, room))
            self.conn.commit()
            messagebox.showinfo("✅ Succès", "Séance ajoutée")
            win.destroy()
            self._load_shows(cb, film_map, tree)
        
        tk.Button(win, text="💾 Enregistrer", command=save_show, bg=ACCENT, fg=BG,
                 font=('Arial', 10, 'bold'), padx=20, pady=5).pack(pady=15)

    def _delete_show(self, tree):
        if self.user_role != 'admin':
            messagebox.showwarning("Accès refusé", "❌ Cette fonctionnalité est réservée à l'administrateur")
            return
            
        sel = tree.selection()
        if not sel:
            messagebox.showwarning("Attention", "Sélectionnez une séance")
            return
        vals = tree.item(sel[0])['values']
        sid = vals[0]
        
        if messagebox.askyesno("Confirmer", 
                              f"Supprimer la séance {vals[1]}?\n\n⚠️ Cela supprimera aussi toutes les réservations associées."):
            self.cur.execute("DELETE FROM bookings WHERE show_id=?", (sid,))
            self.cur.execute("DELETE FROM shows WHERE id=?", (sid,))
            self.conn.commit()
            tree.delete(sel[0])
            messagebox.showinfo("✅ Succès", "Séance supprimée")

    def __del__(self):
        if hasattr(self, 'conn'):
            self.conn.close()


# ---------- Run App ----------
if __name__ == "__main__":
    app = CinemaApp()
    app.mainloop()