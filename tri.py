#On fait un programme qui va trier le fichier excel dans le dossier courant
import pandas as pd
import tkinter as tk
import os
# Ajout pour l'arbre de décision
from sklearn.tree import DecisionTreeClassifier, plot_tree
import matplotlib.pyplot as plt
# Pour les règles d'association
from tkinter import filedialog, messagebox, ttk
import os
from sklearn.tree import DecisionTreeClassifier, plot_tree
import matplotlib.pyplot as plt

class ApplicationTriExcel:

    def effectuer_tri(self):
        # Récupérer les colonnes sélectionnées
        indices = self.liste_colonnes.curselection()
        if not indices:
            messagebox.showwarning("Tri", "Veuillez sélectionner au moins une colonne pour trier.")
            return
        colonnes = [self.liste_colonnes.get(i) for i in indices]
        ordre = self.ordre_var.get() == "Croissant"
        try:
            df_trie = self.df.sort_values(by=colonnes, ascending=ordre)
            self.df = df_trie  # Met à jour le DataFrame courant
            self.status_var.set(f"✅ Tri effectué sur {len(df_trie)} lignes.")
            # Afficher l'arbre de décision après le tri
            self.afficher_arbre_decision(df_trie)
        except Exception as e:
            messagebox.showerror("Erreur", f"Erreur lors du tri :\n{e}")
    def __init__(self):
        self.root = tk.Tk()
        self.root.title("Tri de 1000+ Enregistrements Excel")
        self.root.geometry("600x400")

        # Charger automatiquement le fichier du dossier courant
        self.chemin_fichier = os.path.join(os.getcwd(), "Jeu_Credit_Bancaire_1000.xlsx")
        self.df = None

        self.creer_interface()
        self.charger_fichier_par_defaut()
    
    def creer_interface(self):
        # Frame principal
        main_frame = ttk.Frame(self.root, padding="20")
        main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))

        # Affichage du fichier utilisé
        ttk.Label(main_frame, text="Fichier Excel utilisé :").grid(row=0, column=0, sticky=tk.W, pady=5)
        ttk.Label(main_frame, text=os.path.basename(self.chemin_fichier)).grid(row=0, column=1, pady=5)

        # Colonnes disponibles
        ttk.Label(main_frame, text="Colonnes disponibles:").grid(row=1, column=0, sticky=tk.W, pady=5)
        self.liste_colonnes = tk.Listbox(main_frame, height=6, selectmode=tk.MULTIPLE)
        self.liste_colonnes.grid(row=2, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=5)

        # Ordre de tri
        ttk.Label(main_frame, text="Ordre de tri:").grid(row=3, column=0, sticky=tk.W, pady=5)
        self.ordre_var = tk.StringVar(value="Croissant")
        ttk.Combobox(main_frame, textvariable=self.ordre_var, 
                    values=["Croissant", "Décroissant"]).grid(row=3, column=1, pady=5)

        # Bouton de tri
        self.btn_trier = ttk.Button(main_frame, text="🔽 Trier les Données", command=self.effectuer_tri, state="disabled")
        self.btn_trier.grid(row=4, column=0, columnspan=2, pady=20)

        # Barre de progression
        self.progress = ttk.Progressbar(main_frame, mode='indeterminate')
        self.progress.grid(row=5, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=5)

        # Statut
        self.status_var = tk.StringVar(value="Prêt")
        ttk.Label(main_frame, textvariable=self.status_var).grid(row=6, column=0, columnspan=2, pady=5)

    def charger_fichier_par_defaut(self):
        if self.chemin_fichier and os.path.exists(self.chemin_fichier):
            if not self.chemin_fichier.lower().endswith('.xlsx'):
                self.status_var.set("❌ Le fichier doit être au format .xlsx !")
                self.btn_trier.config(state="disabled")
                messagebox.showerror("Erreur", "Le fichier doit être au format .xlsx (Excel 2007 ou plus récent). Veuillez le convertir et réessayer.")
                return
            try:
                self.status_var.set("Chargement en cours...")
                self.progress.start()
                self.df = pd.read_excel(self.chemin_fichier, engine='openpyxl')
                # Mettre à jour la liste des colonnes
                self.liste_colonnes.delete(0, tk.END)
                for colonne in self.df.columns:
                    self.liste_colonnes.insert(tk.END, colonne)
                self.btn_trier.config(state="normal")
                self.status_var.set(f"✅ {len(self.df)} enregistrements chargés - {len(self.df.columns)} colonnes")
                self.progress.stop()
                    # Code pour gérer le chargement des données
            except Exception as e:
                messagebox.showerror("Erreur", f"Impossible de charger le fichier :\n{e}")
                self.progress.stop()
                def creer_interface(self):
                        # Frame principal
                        main_frame = ttk.Frame(self.root, padding="20")
                        main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))

                        # Affichage du fichier utilisé
                        ttk.Label(main_frame, text="Fichier Excel utilisé :").grid(row=0, column=0, sticky=tk.W, pady=5)
                        ttk.Label(main_frame, text=os.path.basename(self.chemin_fichier)).grid(row=0, column=1, pady=5)

                        # Colonnes disponibles
                        ttk.Label(main_frame, text="Colonnes disponibles:").grid(row=1, column=0, sticky=tk.W, pady=5)
                        self.liste_colonnes = tk.Listbox(main_frame, height=6, selectmode=tk.MULTIPLE)
                        self.liste_colonnes.grid(row=2, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=5)

                        # Ordre de tri
                        ttk.Label(main_frame, text="Ordre de tri:").grid(row=3, column=0, sticky=tk.W, pady=5)
                    # Bouton de tri (removing the button)
                    # self.btn_trier = ttk.Button(main_frame, text="🔽 Trier les Données", command=self.effectuer_tri, state="disabled")
                    # self.btn_trier.grid(row=4, column=0, columnspan=2, pady=20)
                    # Barre de progression (removing the progress bar)
                    # self.progress = ttk.Progressbar(main_frame, mode='indeterminate')
                    # self.progress.grid(row=5, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=5)
                    # Statut (removing the status label)
                    # self.status_var = tk.StringVar(value="Prêt")
                    # ttk.Label(main_frame, textvariable=self.status_var).grid(row=6, column=0, columnspan=2, pady=5)

                        # Barre de progression
                        self.progress = ttk.Progressbar(main_frame, mode='indeterminate')
                        self.progress.grid(row=5, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=5)

                        # Statut
                        self.status_var = tk.StringVar(value="Prêt")
                        ttk.Label(main_frame, textvariable=self.status_var).grid(row=6, column=0, columnspan=2, pady=5)

    def afficher_arbre_decision(self, df):
        # On cherche une colonne cible (par défaut la dernière colonne)
        if df.shape[1] < 2:
            messagebox.showwarning("Arbre de décision", "Pas assez de colonnes pour générer un arbre de décision.")
            return
        X = df.iloc[:, :-1]
        y = df.iloc[:, -1]
        # On ne garde que les colonnes numériques/catégorielles pour X
        X = X.select_dtypes(include=["number", "category", "object"])
        # Encodage des variables catégorielles si besoin
        X = pd.get_dummies(X)
        try:
            clf = DecisionTreeClassifier(max_depth=4)
            clf.fit(X, y)
            plt.figure(figsize=(12, 6))
            plot_tree(clf, feature_names=X.columns, class_names=[str(c) for c in set(y)], filled=True, rounded=True)
            plt.title("Arbre de Décision sur les données triées")
            plt.show()
        except Exception as e:
            messagebox.showerror("Erreur arbre de décision", f"Impossible d'afficher l'arbre de décision :\n{e}")


# Lancement de l'application
if __name__ == "__main__":
    app = ApplicationTriExcel()
    app.root.mainloop()