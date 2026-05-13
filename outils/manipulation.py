import pandas as pd
from pathlib import Path
import os
import sys
import shutil  # Nécessaire pour la sauvegarde (backup)
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
import re
from collections import defaultdict
from typing import List, Tuple, Dict, Set

def fusionner_dat(dossier_entree, recursif=True):
    """
    Parcourt un dossier (et ses sous-dossiers si recursif=True) pour assembler
    tous les fichiers *.dat, les trier par fréquence et générer un fichier unique.
    """
    path_in = Path(dossier_entree)
    
    if not path_in.exists():
        print(f"❌ Erreur : Le dossier {path_in} n'existe pas.")
        return

    # 1. Récupération des fichiers
    pattern = "*.dat"
    if recursif:
        print(f"🔍 Recherche récursive de '{pattern}' dans {path_in.name} et ses sous-dossiers...")
        fichiers = list(path_in.rglob(pattern))
    else:
        print(f"🔍 Recherche de '{pattern}' dans {path_in.name} uniquement...")
        fichiers = list(path_in.glob(pattern))
    
    if not fichiers:
        print(f"⚠️ Aucun fichier {pattern} trouvé.")
        return

    print(f"📦 Traitement de {len(fichiers)} fichiers...")

    dfs = []
    count = 0
    
    for fichier in fichiers:
        try:
            df_temp = pd.read_csv(fichier, sep=r'\s+', header=None, engine='python')
            if df_temp.shape[1] >= 2:
                dfs.append(df_temp)
                count += 1
                if count % 50 == 0:
                    print(f"   ... {count} fichiers lus ...")
        except Exception as e:
            print(f"❌ Erreur lecture {fichier.name} : {e}")

    if not dfs:
        print("❌ Aucune donnée valide récupérée.")
        return

    print("🔄 Fusion et tri des données en cours...")

    # 2. Concaténation et Tri
    df_final = pd.concat(dfs, ignore_index=True)
    df_final[0] = pd.to_numeric(df_final[0], errors='coerce')
    df_final.dropna(subset=[0], inplace=True)
    df_final.sort_values(by=0, ascending=True, inplace=True)
    
    if df_final.empty:
        print("⚠️ Le fichier final est vide après nettoyage.")
        return

    # 3. Sauvegarde
    min_val = df_final.iloc[0, 0]
    max_val = df_final.iloc[-1, 0]
    min_str = int(min_val / 1000)
    max_str = int(max_val / 1000)
    
    nom_sortie = f"spectre_complet_{min_str}_{max_str}.dat"
    chemin_sortie = path_in / nom_sortie
    
    try:
        df_final.to_csv(chemin_sortie, sep=' ', index=False, header=False)
        print(f"✅ TERMINÉ !")
        print(f"📍 Plage : {min_val:.2f} - {max_val:.2f} MHz")
        print(f"📊 Total points : {len(df_final)}")
        print(f"💾 Sauvegardé sous : {chemin_sortie}")
    except PermissionError:
        print(f"❌ Erreur d'écriture : Le fichier {nom_sortie} est peut-être ouvert.")

def auto_adjust_columns(fichier_sortie):
    """
    Ajuste automatiquement la largeur des colonnes selon le contenu.
    """
    wb = load_workbook(fichier_sortie)
    ws = wb.active  # Première feuille
    
    for column_cells in ws.columns:
        length = max(len(str(cell.value)) if cell.value is not None else 0
                     for cell in column_cells)
        column_letter = get_column_letter(column_cells[0].column)
        if length > 0:
            ws.column_dimensions[column_letter].width = length + 2  # padding
    
    wb.save(fichier_sortie)

def marquer_transitions(fichier_excel, fichier_lin):
    """
    Lit un fichier Excel et marque d'un 'X' les transitions présentes dans le fichier .lin.
    Préserve les lignes marquées 'n' manuellement.
    + Auto-ajustement des colonnes.
    """
    print(f"--- Traitement de : {fichier_excel} ---")
    
    transitions_assignees = set()
    
    if not os.path.exists(fichier_lin):
        print(f"ERREUR : Le fichier .lin '{fichier_lin}' est introuvable.")
        return

    try:
        with open(fichier_lin, 'r') as f:
            for line in f:
                parts = line.strip().split()
                if len(parts) >= 6:
                    try:
                        qns = tuple(map(int, parts[:6]))
                        transitions_assignees.add(qns)
                    except ValueError:
                        continue
        print(f"-> {len(transitions_assignees)} transitions lues dans le fichier .lin.")
    except Exception as e:
        print(f"Erreur lecture .lin : {e}")
        return

    if not os.path.exists(fichier_excel):
        print(f"ERREUR : Le fichier Excel '{fichier_excel}' est introuvable.")
        return

    try:
        df = pd.read_excel(fichier_excel)
    except Exception as e:
        print(f"Erreur lecture Excel : {e}")
        return

    print("-> Vérification des correspondances...")

    def verifier(row):
        valeur_actuelle = row.get('Assignée')
        if str(valeur_actuelle).strip().lower() == 'n':
            return 'n'
        
        try:
            cle = (
                int(row['J']), int(row['Ka']), int(row['Kc']),
                int(row["J'"]), int(row["Ka'"]), int(row["Kc'"])
            )
            return "X" if cle in transitions_assignees else ""
        except:
            return "?"

    df['Assignée'] = df.apply(verifier, axis=1)

    nom_base, extension = os.path.splitext(fichier_excel)
    fichier_sortie = f"{nom_base}{extension}"
    
    try:
        # Écriture Excel normale
        df.to_excel(fichier_sortie, index=False)
        
        # Auto-ajustement des colonnes
        auto_adjust_columns(fichier_sortie)
        
        nb_trouve = df['Assignée'].value_counts().get('X', 0)
        nb_n = df['Assignée'].value_counts().get('n', 0) + df['Assignée'].value_counts().get('N', 0)
        
        print(f"--- Terminé ! ---")
        print(f"Résultat sauvegardé dans : {fichier_sortie}")
        print(f"Nombre de croix ('X') ajoutées : {nb_trouve}")
        print(f"Nombre de 'n' préservés        : {nb_n}")
        print(f"📏 Colonnes auto-dimensionnées.")
        
    except PermissionError:
        print("\n!!! ERREUR : Impossible d'écrire le fichier Excel (Fichier ouvert ?). !!!")
    except Exception as e:
        print(f"Erreur finale : {e}")

def corriger_lin(fichier_input, fichier_output):
    """
    Ouvre un fichier_output (.lin) et remplace ses lignes par celles du fichier_input
    lorsque la transition (6 premiers chiffres) correspond.
    Crée automatiquement un backup de fichier_output avant modification.
    """
    print(f"--- MISE À JOUR .LIN ---")
    
    # Vérification des fichiers
    if not os.path.exists(fichier_input):
        print(f"❌ Erreur : Le fichier source '{fichier_input}' n'existe pas.")
        return
    
    if not os.path.exists(fichier_output):
        print(f"❌ Erreur : Le fichier cible '{fichier_output}' n'existe pas.")
        return

    fichier_backup = fichier_output + ".backup"
    fichier_resultat = fichier_output + ".temp"

    # 1. Sauvegarde de sécurité
    print(f"0. Création du backup...")
    try:
        shutil.copy2(fichier_output, fichier_backup)
        print(f"   >> Backup créé : {fichier_backup}")
    except Exception as e:
        print(f"   >> Erreur lors du backup : {e}")
        return # On arrête si on ne peut pas faire de backup

    reference_lignes = {}

    try:
        # 2. Chargement de la source
        print(f"1. Lecture de la source : {fichier_input}")
        with open(fichier_input, 'r') as f_in:
            for line in f_in:
                elements = line.split()
                if len(elements) >= 6:
                    cle_transition = tuple(elements[:6])
                    reference_lignes[cle_transition] = line

        print(f"   >> {len(reference_lignes)} transitions chargées.")

        # 3. Traitement
        print(f"2. Comparaison et écriture...")
        lignes_modifiees = 0
        
        with open(fichier_output, 'r') as f_out, open(fichier_resultat, 'w') as f_res:
            for line in f_out:
                elements = line.split()
                match_trouve = False
                
                if len(elements) >= 6:
                    cle_transition = tuple(elements[:6])
                    
                    if cle_transition in reference_lignes:
                        f_res.write(reference_lignes[cle_transition])
                        match_trouve = True
                        lignes_modifiees += 1
                
                if not match_trouve:
                    f_res.write(line)

        print(f"   >> {lignes_modifiees} lignes remplacées.")

        # 4. Finalisation
        os.remove(fichier_output) # Supprime l'ancien
        os.rename(fichier_resultat, fichier_output) # Renomme le temporaire
        
        print(f"✅ SUCCÈS : '{fichier_output}' mis à jour.")

    except Exception as e:
        print(f"❌ UNE ERREUR EST SURVENUE : {e}")
        if os.path.exists(fichier_resultat):
            os.remove(fichier_resultat)

def extraire_transitions(fichier_input, fichier_output, k_min, k_max, freq_min, freq_max):
    """
    Lit un fichier .lin et extrait dans fichier_output les lignes qui respectent :
    1. K (Ka) compris entre k_min et k_max (inclus)
    2. Fréquence comprise entre freq_min et freq_max (inclus)
    """
    print(f"--- EXTRACTION DE DONNÉES ---")
    print(f"Source : {fichier_input}")
    print(f"Cible  : {fichier_output}")
    print(f"Filtres: K=[{k_min}-{k_max}], Freq=[{freq_min}-{freq_max}]")

    if not os.path.exists(fichier_input):
        print(f"❌ Erreur : Fichier source introuvable.")
        return

    lignes_gardees = 0
    total_lignes = 0

    try:
        with open(fichier_input, 'r') as f_in, open(fichier_output, 'w') as f_out:
            for line in f_in:
                parts = line.split()
                
                # Vérification de sécurité (format standard .lin a min 7 colonnes)
                # J' Ka' Kc' J'' Ka'' Kc'' Freq ...
                if len(parts) >= 7:
                    try:
                        # Récupération des valeurs
                        # Ka' est à l'index 1, Ka'' à l'index 4
                        ka_prime = int(parts[1])
                        ka_seconde = int(parts[4])
                        
                        freq = float(parts[6])

                        # --- LOGIQUE DE FILTRE ---
                        # 1. On vérifie la Fréquence
                        if freq_min <= freq <= freq_max:
                            
                            # 2. On vérifie le K
                            # On regarde si Ka' OU Ka'' est dans la plage (souvent Ka' == Ka'')
                            if (k_min <= ka_prime <= k_max) :
                                
                                # Si tout est bon, on écrit la ligne ORIGINALE
                                f_out.write(line)
                                lignes_gardees += 1
                                
                    except ValueError:
                        # Si une ligne est un commentaire ou mal formée, on l'ignore
                        pass
                
                total_lignes += 1

        print(f"✅ Terminé !")
        print(f"📊 Résultat : {lignes_gardees} lignes extraites sur {total_lignes} lues.")
        print(f"💾 Fichier créé : {fichier_output}")

    except Exception as e:
        print(f"❌ Une erreur est survenue : {e}")

def fusionner_lin(dossier_entree):
    """
    1. Cherche tous les fichiers LFAA*.lin dans le dossier ET les sous-dossiers.
    2. Lit chaque ligne brute.
    3. Trie par K (colonne 2) puis par J (colonne 1).
    4. Réécrit les lignes exactement comme à l'origine dans un fichier unique.
    """
    
    path_in = Path(dossier_entree)
    
    if not path_in.exists():
        print(f"❌ Erreur : Le dossier {path_in} n'existe pas.")
        return

    # 1. Recherche Récursive (rglob cherche dans tous les sous-dossiers)
    print(f"🔍 Recherche de 'LFAA*.lin' dans {path_in} et ses sous-dossiers...")
    fichiers = list(path_in.rglob("LFAA*.lin"))
    
    if not fichiers:
        print("⚠️ Aucun fichier trouvé.")
        return

    print(f"📦 {len(fichiers)} fichiers trouvés. Lecture en cours...")

    # Liste pour stocker (K, J, Ligne_Brute)
    lignes_triees = []
    
    count_lignes = 0

    for fichier in fichiers:
        try:
            # encoding='utf-8' ou 'latin-1' selon votre système
            with open(fichier, 'r', encoding='utf-8', errors='replace') as f:
                for line in f:
                    # On ignore les lignes vides
                    if not line.strip():
                        continue
                    
                    try:
                        # On découpe juste pour extraire les nombres de tri
                        parts = line.split()
                        
                        # Il faut au moins J et K
                        if len(parts) >= 2:
                            # J est le 1er nombre, K est le 2eme nombre
                            j_val = int(parts[0])
                            k_val = int(parts[1])
                            
                            # On stocke K en premier pour que le tri se fasse dessus
                            # On stocke 'line' pour garder le formatage exact
                            lignes_triees.append((k_val, j_val, line))
                            count_lignes += 1
                            
                    except ValueError:
                        # Si la ligne ne commence pas par un chiffre, on l'ignore (ex: header)
                        pass
                        
        except Exception as e:
            print(f"❌ Erreur lecture {fichier.name} : {e}")

    if not lignes_triees:
        print("❌ Aucune donnée valide récupérée.")
        return

    print(f"🔄 Tri de {count_lignes} lignes (K croissant, puis J croissant)...")

    # 2. Le Tri
    # Python trie les tuples : d'abord le 1er élément (K), si égalité le 2eme (J)
    lignes_triees.sort()

    # 3. Sauvegarde
    nom_sortie = "LFAA_COMPLET_TRIE.lin"
    chemin_sortie = path_in / nom_sortie

    try:
        with open(chemin_sortie, 'w', encoding='utf-8') as f_out:
            for item in lignes_triees:
                # item[2] est la ligne brute originale
                f_out.write(item[2])
        
        print(f"✅ TERMINÉ !")
        print(f"💾 Fichier sauvegardé ici : {chemin_sortie}")
        
    except PermissionError:
        print(f"❌ Impossible d'écrire le fichier {nom_sortie}. Vérifiez qu'il n'est pas ouvert.")

def parse_lin_transitions_with_lines(filename: str) -> Dict[Tuple[int, int, int, int, int, int], List[str]]:
    """
    Parse un fichier .lin et extrait les 6 nombres quantiques + les lignes complètes.
    
    Returns:
        Dict: clé = (J' Ka' Kc' J'' Ka'' Kc'') → liste des lignes matching cette transition.
    """
    transitions = defaultdict(list)
    with open(filename, 'r') as f:
        for line_num, line in enumerate(f, 1):
            orig_line = line  # Garde la ligne originale
            line = line.strip()
            if not line or line.startswith(('REJET', '#')):
                continue
            match = re.match(r'(\d+)\s+(\d+)\s+(\d+)\s+(\d+)\s+(\d+)\s+(\d+)', line)
            if match:
                Jup, Kaup, Kcup, Jlo, Kalo, Kclo = map(int, match.groups())
                key = (Jup, Kaup, Kcup, Jlo, Kalo, Kclo)
                transitions[key].append(f"{orig_line.rstrip()}")
    return transitions

def compare_lin_files_to_new_file(file1: str, file2: str, output_file: str = "nouvelles_transitions.lin"):
    """
    Compare deux fichiers .lin et écrit les lignes de file2 absentes de file1 dans output_file.
    """
    trans1 = parse_lin_transitions_with_lines(file1)
    trans2 = parse_lin_transitions_with_lines(file2)
    
    only_in_file2 = set(trans2.keys()) - set(trans1.keys())
    
    print(f"📊 Transitions dans {file1}: {len(trans1)}")
    print(f"📊 Transitions dans {file2}: {len(trans2)}")
    print(f"➕ Nouvelles transitions uniques: {len(only_in_file2)}")
    
    with open(output_file, 'w') as out:
        sorted_new = sorted(only_in_file2, key=lambda t: (t[1], t[4]))  # Tri par J' puis J''
        
        for trans in sorted_new:
            for line_text in trans2[trans]:
                out.write(line_text + "\n")
    
    print(f"✅ Fichier créé: {output_file} ({len(only_in_file2)} nouvelles transitions)")
    
    # Aperçu console
    print("\n🔍 Aperçu des 10 premières nouvelles transitions:")
    for i, trans in enumerate(sorted_new[:10]):
        print(f"  {i+1:2d}: {trans} → {len(trans2[trans])} ligne(s)")
    
    return sorted_new