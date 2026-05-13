import pandas as pd
import numpy as np
from pathlib import Path


def cat_to_df(file_path):
    """
        Permet de convertir un fichier catalogue .cat en DataFrame pandas
        
        Entrées :
            file_path : str, chemin/nom du fichier .cat
        Sorties :
            df : DataFrame, liste des transitions présentes dans le fichier .cat
    """
    path = Path(file_path)
    if path.suffix == '':
        path = path.with_suffix('.cat')

    if not path.exists():
        print(f"[ERREUR] Le fichier {path} n'existe pas.")
        return None

    col_specs = [
        (0, 13), (13, 21), (21, 29), (29, 31), (31, 41), (41, 44),
        (44, 51), (51, 55), (55, 57), (57, 59), (59, 61), (61, 63),
        (63, 65), (65, 67), (67, 69), (69, 71), (71, 73), (73, 75),
        (75, 77), (77, 79)
    ]
    col_names = [
        'FREQ', 'ERR', 'LGINT', 'DR', 'ELO', 'GUP', 'TAG', 'QNFMT',
        'J', 'Ka', 'Kc', 'QN4', 'QN5', 'QN6',
        "J'", "Ka'", "Kc'", 'QN10', 'QN11', 'QN12'
    ]

    try:
        df = pd.read_fwf(
            path, colspecs=col_specs, header=None,
            names=col_names, dtype={'TAG': str, 'QNFMT': str}
        )
        return df
    except Exception as e:
        print(f"[ERREUR] Erreur lecture : {e}")
        return None


def tri_cat(file, min_freq, max_freq=None):
    """
        Permet de filtrer le catalogue sur une plage de fréquences
    """
    print(f"🔄 Lecture du fichier {file}...")

    df_cat = cat_to_df(file)
    if df_cat is None:
        return None

    # Conversion en numérique pour être sûr des comparaisons
    df_cat['FREQ'] = pd.to_numeric(df_cat['FREQ'], errors='coerce')

    # Filtrage : Min est toujours appliqué
    mask = df_cat['FREQ'] >= min_freq
    
    # Si max_freq est fourni, on ajoute la condition au masque
    if max_freq is not None:
        mask &= (df_cat['FREQ'] <= max_freq)

    df_filtered = df_cat[mask].copy()

    if df_filtered.empty:
        print(f"[ERREUR] Aucune donnée trouvée entre {min_freq} et {max_freq if max_freq else 'la fin'}.")
        return None

    df_filtered.dropna(axis=1, how='all', inplace=True)

    print(f"📊 Lignes conservées : {len(df_filtered)}")
    return df_filtered


def frequences_fichiers(chemin):
    """
        Parcourt le dossier ou sont les fichiers expérimentaux (.dat) et note le nom, la fréquence minimale et maximale pour chaque fichier.
        
        Entrées :
            chemin : str, dossier ou sont stockés les fichiers .dat
        Sorties :
            df : DataFrame, contient le nom de chaque fichier avec sa fréquence minimale et maximale
    """
    dossier_racine = Path(chemin)

    noms, mins, maxs = [], [], []

    for chemin_fichier in dossier_racine.rglob('*.dat'):
        try:
            data = np.loadtxt(chemin_fichier)

            if data.size > 0:
                col = data[:, 0] if data.ndim > 1 else data
                noms.append(chemin_fichier.name)
                mins.append(np.min(col))
                maxs.append(np.max(col))

        except Exception as e:
            print(f"[ERREUR] Impossible de lire {chemin_fichier.name} : {e}")

    df = pd.DataFrame({'Nom': noms, 'Min': mins, 'Max': maxs})
    print(f"Analyse terminée. {len(noms)} fichiers traités avec succès.")
    return df


def id_cat(file, chemin, min_freq, nom_sortie):
    """
        Permet de comparer les fréquences des transitions du catalogue avec les fréquences de chaque fichier afin de les renseigner dans un fichier Excel trié par Ka et J croissants.
        
        Entrées :
            file : str, chemin/nom du fichier .cat
            chemin : str, dossier ou sont stockés les fichiers .dat
            min_freq : str, fréquence à partir de laquelle on garde les raies
            nom_sortie : str, nom du fichier de sortie
        Sorties :
            df_filtered : DataFrame, contient les transitions gardées
    """
    df_cat = tri_cat(file, min_freq)
    if df_cat is None:
        return

    df_ranges = frequences_fichiers(chemin)

    frequence = []
    nom = []
    J = []
    J_prim = []
    Ka = []
    Ka_prim = []
    Kc = []
    Kc_prim = []
    err = []
    lgint = []

    # --- Parcours des raies du catalogue ---
    for i in range(len(df_cat)):
        freq = df_cat.iloc[i]['FREQ']

        # --- Test sur tous les fichiers FFT ---
        for j in range(len(df_ranges)):
            if df_ranges.iloc[j]['Min'] < freq < df_ranges.iloc[j]['Max']:

                frequence.append(freq)
                nom.append(df_ranges.iloc[j]['Nom'])

                J.append(df_cat.iloc[i]["J"])
                J_prim.append(df_cat.iloc[i]["J'"])
                Ka.append(df_cat.iloc[i]["Ka"])
                Ka_prim.append(df_cat.iloc[i]["Ka'"])
                Kc.append(df_cat.iloc[i]["Kc"])
                Kc_prim.append(df_cat.iloc[i]["Kc'"])
                err.append(df_cat.iloc[i]["ERR"])
                lgint.append(df_cat.iloc[i]["LGINT"])

    # --- Construction du DataFrame final ---
    df_resultats = pd.DataFrame({
        'Fréquence': frequence,
        'Erreur': err,
        'Intensité log': lgint,
        'J': J,
        'Ka': Ka,
        'Kc': Kc,
        "J'": J_prim,
        "Ka'": Ka_prim,
        "Kc'": Kc_prim,
        'Nom Fichier': nom
    })

    df_resultats['Ka'] = pd.to_numeric(df_resultats['Ka'], errors='coerce')
    df_resultats['J'] = pd.to_numeric(df_resultats['J'], errors='coerce')

    df_resultats.sort_values(by=['Ka', 'J'], inplace=True)

    df_resultats.to_excel(nom_sortie+'.xlsx', index=False)
    print(f"Fichier créé : {nom_sortie}.xlsx")
