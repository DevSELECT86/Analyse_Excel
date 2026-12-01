# Analyse Excel (.xlsx)

![Capture d'écran de l'application](<Capture d'écran 2026-12-01 081152.png>)


Script PowerShell (accompagné de son lanceur `.bat`) permettant de nettoyer automatiquement des classeurs Excel en ne conservant que leur première feuille, puis d'analyser leur contenu textuel par rapport à un répertoire de fichiers indexés.

## Fonctionnalités

* **Nettoyage des classeurs :** Parcourt tous les fichiers `.xlsx` à la racine du projet (en ignorant les fichiers temporaires `~$*`) et supprime toutes les feuilles à l'exception de la première via COM Automation.
* **Indexation récursive :** Scanne le sous-dossier `Fichiers` et indexe les noms de tous les fichiers présents (sans leur extension, insensible à la casse).
* **Lecture rapide XML / OpenXML :** Extrait le texte des cellules et vérifie les cellules fusionnées directement depuis la structure ZIP interne des fichiers `.xlsx` (`xl/workbook.xml`, `xl/sharedStrings.xml`), sans avoir à rouvrir Excel pour la phase d'analyse.

## Structure attendue du dossier

Pour fonctionner correctement, votre dossier de travail doit respecter l'arborescence suivante :

```text
Analyse_Excel/
├── lanceur.bat          # Fichier de lancement rapide
├── script.ps1           # Script PowerShell principal
├── fichier1.xlsx        # Vos fichiers Excel à traiter
├── fichier2.xlsx
└── Fichiers/            # Dossier obligatoire contenant les fichiers à indexer
    ├── documentA.pdf
    └── sous-dossier/
        └── documentB.txt
```

## Prérequis

* **Système d'exploitation :** Windows
* **Logiciel :** Microsoft Excel installé localement (requis pour l'étape de suppression des feuilles via `Excel.Application`)
* **PowerShell :** Version 5.1 ou supérieure (inclus par défaut dans Windows 10/11)

## Utilisation

1. Placez vos fichiers `.xlsx` à la racine du dossier contenant le script.
2. Assurez-vous qu'un sous-dossier nommé **`Fichiers`** existe au même niveau et contient les éléments à indexer.
3. Double-cliquez sur le fichier **`.bat`** pour exécuter l'analyse.

> **⚠️ Attention :** La suppression des feuilles secondaires modifie et sauvegarde directement les fichiers `.xlsx` d'origine. Pensez à faire une sauvegarde de vos classeurs avant la première exécution.

