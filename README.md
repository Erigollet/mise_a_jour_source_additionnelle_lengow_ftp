# Excel to FTP — Source Add Global Export

Application desktop Windows permettant de lire une feuille spécifique d'un fichier Excel (`.xlsm`), de générer un CSV formaté et de l'uploader automatiquement sur un serveur FTP.

Développée avec Python + Tkinter, distribuable sous forme d'exécutable `.exe` via PyInstaller, sans installation Python requise sur les postes utilisateurs.

---

## Fonctionnalités

- Lecture d'une feuille spécifique d'un fichier Excel `.xlsm`
- Nettoyage automatique des retours à la ligne dans les cellules (réels et échappés)
- Export CSV avec séparateur `|` en encodage UTF-8-sig
- Copie optionnelle du CSV dans un dossier supplémentaire
- Sauvegarde horodatée du CSV généré
- Upload FTP automatique avec vérification
- Fenêtre de confirmation avant écrasement (affiche date et taille du fichier existant)
- Configuration complète via interface graphique, sauvegardée dans le registre Windows
- Logs rotatifs (14 jours) dans `%LOCALAPPDATA%\source_add_logs\`
- Compatible PyInstaller pour distribution en `.exe`

---

## Prérequis

- Windows 10 / 11
- Python 3.11+ (pour le développement uniquement)
- Les dépendances listées dans `requirements.txt`

---

## Installation (développement)

```powershell
git clone https://github.com/<votre-utilisateur>/<nom-du-repo>.git
cd <nom-du-repo>

python -m venv .venv
.venv\Scripts\activate

pip install -r requirements.txt
```

### Lancer le script

```powershell
python mise_a_jour_source_additionnelle_ftp_publique.py
```

---

## Configuration

Au premier lancement, l'onglet **Paramètres** s'ouvre automatiquement.

### Chemins

| Paramètre | Description |
|---|---|
| Dossier contenant l'Excel | Chemin vers le dossier contenant votre fichier `.xlsm` |
| Dossier de sortie principal | Dossier où sera enregistré le CSV généré |
| Dossier de sortie supplémentaire | Copie du CSV dans un second dossier (optionnel) |
| Dossier de sauvegarde | Sauvegardes horodatées du CSV (optionnel) |

### FTP

| Paramètre | Description |
|---|---|
| Hôte FTP | Adresse du serveur FTP |
| Utilisateur FTP | Identifiant de connexion |
| Mot de passe FTP | Mot de passe (masqué, stocké dans le registre Windows) |
| Chemin distant | Chemin complet du fichier sur le serveur (ex: `/dossier/fichier.csv`) |

> Tous les paramètres sont sauvegardés dans le registre Windows sous `HKEY_CURRENT_USER\Software\MyApp\SourceAddGlobal`. Aucun fichier de configuration n'est créé sur le disque, aucun identifiant n'est stocké en clair dans le code.

---

## Adapter à votre contexte

Les constantes suivantes sont à modifier en haut du fichier selon votre besoin :

```python
# Clé de registre — à adapter selon votre organisation
REG_KEY = r"Software\MyApp\SourceAddGlobal"

# Nom du fichier Excel source et de la feuille à lire
EXCEL_FILENAME = "source additionnelle global.xlsm"
SHEET_NAME     = "source add global"

# Nom du fichier CSV généré
CSV_FILENAME   = "Source_Add_Global_Lengow.csv"
```

---

## Compiler en .exe

```powershell
pip install pyinstaller

pyinstaller --onefile --windowed --name "SourceAddExport" `
  --hidden-import openpyxl `
  --hidden-import pandas `
  mise_a_jour_source_additionnelle_ftp_publique.py
```

L'exécutable sera généré dans le dossier `dist\`. Il embarque Python et toutes les dépendances — aucune installation n'est requise sur la machine de destination.

---

## Structure des logs

Les logs sont écrits dans `%LOCALAPPDATA%\source_add_logs\` :

| Fichier | Contenu |
|---|---|
| `source_add_global.log` | Log complet avec rotation quotidienne (14 jours conservés) |
| `last_run.log` | Résumé de la dernière exécution |

---

## Dépendances

```
pandas
openpyxl
```

> `tkinter` et `ftplib` sont inclus dans la bibliothèque standard Python.

---

## Licence

MIT