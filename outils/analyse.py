import pandas as pd
import numpy as np

def analyze_fit(name_file, coupling=False) :
    """
        Permet d'analyser n'importe quel fichier .fit pour ressortir un dictionnaire avec tous les résultats. Regarde toutes les itérations (s'il y a plusieurs itérations dans le fit, il prend en compte pour ne garder que la 
        dernière). 
        Entrées :
            name_file : str, chemin du fichier .fit à analyser
            coupling : bool, False par défaut, précise qu'il y a deux états dans le même fit et récupère en plus la valeur (1 ou 0) pour identifier quel état est considéré
        
        Sorties :
            data_list : list, résultats extraits du fichier
    """
    with open(name_file, 'r') as f :
        for line in f :
            if "EXP.FREQ." in line and "CALC.FREQ" in line :
                data_list = []
                continue
            parts = line.split()
            if len(parts) >= 12 and parts[1].isdigit() :
                if coupling == True :
                    try :
                        data_list.append({
                            'J': int(parts[1]),
                            'Ka': int(parts[2]),
                            'Kc': int(parts[3]),
                            'v_state': int(parts[4]),
                            'J_prim': int(parts[5]),
                            'Ka_prim': int(parts[6]),
                            'Kc_prim': int(parts[7]),
                            'residuals': float(parts[11])
                        })
                    except ValueError :
                        continue 
                else :
                    try :
                        data_list.append({
                            'J': int(parts[1]),
                            'Ka': int(parts[2]),
                            'Kc': int(parts[3]),
                            'J_prim': int(parts[4]),
                            'Ka_prim': int(parts[5]),
                            'Kc_prim': int(parts[6]),
                            'residuals': float(parts[9])
                        })
                    except ValueError :
                        continue 
    
    return data_list

def get_stats(name_file, coupling=False):
    """
        Appelle analyze_fit et calcule les moyennes par Ka et état v.
        Entrées :
            name_file : str, chemin du fichier .fit à analyser
            coupling : bool, False par défaut, précise qu'il y a deux états dans le même fit et récupère en plus la valeur (1 ou 0) pour identifier quel état est considéré
        
        Sorties :
            stats_v0, stats_v1 : DataFrame, résultats extraits du fichier
    """
    # 1. Récupération des données via la première fonction
    df = pd.DataFrame(analyze_fit(name_file, coupling=coupling))
    
    if df.empty:
        return None

    # 2. Calcul des résidus absolus
    df['abs_residuals'] = df['residuals'].abs()

    # 3. Groupement et Agrégation (on garde les lignes où Ka == Ka_prim)
    mask_pure_rot = (df['Ka'] == df['Ka_prim'])
    stats = df[mask_pure_rot].groupby(['v_state', 'Ka'])['abs_residuals'].agg(['mean', 'count', 'std']).reset_index()
    
    # 4. Renommage et calcul du SEM
    stats.columns = ['v_state', 'Ka', 'mean_residuals', 'nb_lines', 'std_deviation']
    stats['sem'] = stats['std_deviation'] / np.sqrt(stats['nb_lines'])

    stats_v0 = stats[stats['v_state'] == 0]
    stats_v1 = stats[stats['v_state'] == 1]
    
    return stats_v0, stats_v1