# 🔧 Jour 7 / 10 — Macro VBA : Rapport Automatique

> **Série : 10 Days of Excel** · Jour 7/10  
> Concepts : Sub · For Each · For i · If/Then/Else · Mise en forme auto · Bouton

---

## 📁 Fichiers du projet

```
Jour7-MacroVBA/
│
├── ventes_vba.csv        ← 25 lignes de ventes (mois, vendeur, montant, objectif)
└── macro_vba_jour7.xlsx
    ├── DONNÉES           ← Source des données importées
    ├── RAPPORT VBA       ← Rapport simulé (ce que la macro génère)
    └── CODE VBA          ← Code complet à copier dans l'éditeur VBA
```

---

## 🚀 Comment lancer la macro

### 1. Ouvrir l'éditeur VBA
```
ALT + F11
```

### 2. Insérer un module
```
Insertion → Module
```

### 3. Coller le code
Copie le code depuis la feuille **CODE VBA** et colle-le dans le module.

### 4. Exécuter
```
F5  ou  ALT+F8 → GenererRapport → Exécuter
```

### 5. Créer un bouton (optionnel)
```
ALT+F8 → CreerBouton → Exécuter
```
Un bouton "▶ Générer Rapport" apparaît sur la feuille active.

---

## 🔑 Les concepts VBA expliqués

### Sub — Déclarer une macro
```vba
Sub GenererRapport()
    ' Ton code ici
End Sub
```
Une `Sub` est une procédure sans valeur de retour.
Elle s'appelle avec `Call GenererRapport()` ou depuis ALT+F8.

---

### Dim — Déclarer une variable
```vba
Dim wsData      As Worksheet    ' Référence à une feuille
Dim lastRow     As Long         ' Nombre entier long
Dim montantTotal As Double      ' Nombre décimal
Dim i           As Long         ' Compteur de boucle
```
Toujours déclarer les variables en haut du Sub — bonne pratique.

---

### Set — Référencer une feuille
```vba
Set wsData   = ThisWorkbook.Sheets("DONNÉES")
Set wsReport = ThisWorkbook.Sheets("RAPPORT VBA")
```
`ThisWorkbook` = le classeur qui contient la macro.

---

### Trouver la dernière ligne (incontournable)
```vba
lastRow = wsData.Cells(Rows.Count, 2).End(xlUp).Row
```
`Rows.Count` = dernière ligne d'Excel (1 048 576).
`.End(xlUp)` remonte jusqu'à la dernière cellule non vide.
Résultat : le numéro de la dernière ligne avec des données.

---

### For Each — Boucle sur une plage
```vba
Dim cell As Range
For Each cell In wsData.Range("F4:F" & lastRow)
    montantTotal = montantTotal + cell.Value
Next cell
```
`For Each` parcourt chaque cellule d'une plage.
Idéal pour additionner, tester ou modifier des valeurs.

---

### For i — Boucle compteur
```vba
For i = 4 To lastRow
    If wsData.Cells(i, 6).Value > wsData.Cells(i, 7).Value Then
        wsData.Cells(i, 6).Interior.Color = RGB(0, 201, 110)   ' Vert
    Else
        wsData.Cells(i, 6).Interior.Color = RGB(239, 68, 68)   ' Rouge
    End If
Next i
```
`Cells(ligne, colonne)` : accède à une cellule par numéro.
`Interior.Color = RGB(r, g, b)` : change la couleur de fond.

---

### Mise en forme automatique
```vba
With wsReport.Range("B6")
    .Font.Size = 16
    .Font.Bold = True
    .Font.Color = RGB(0, 201, 110)
    .Interior.Color = RGB(30, 41, 59)
    .Borders(xlEdgeBottom).LineStyle = xlContinuous
End With
```
`With ... End With` applique plusieurs propriétés au même objet.

---

### Format() — Afficher un nombre proprement
```vba
Format(montantTotal, "#,##0 €")   ' → 97 000 €
Format(Now(), "dd/mm/yyyy")       ' → 15/05/2024
```

---

## 💡 Ce que la macro fait automatiquement

1. **Lit** toutes les données depuis la feuille DONNÉES
2. **Calcule** le CA total avec une boucle For Each
3. **Colorie** les cellules en vert (objectif atteint) ou rouge (en dessous)
4. **Écrit** le résultat dans le rapport avec mise en forme
5. **Affiche** un message de confirmation avec le CA total

---

## ⚠️ Sauvegarder en .xlsm

Un fichier Excel avec des macros VBA doit être sauvegardé en `.xlsm` :
```
Fichier → Enregistrer sous → Format : Classeur Excel prenant en charge les macros
```
Les fichiers `.xlsx` ne conservent pas les macros.

---

## 📋 Raccourcis VBA essentiels

| Action | Raccourci |
|--------|-----------|
| Ouvrir l'éditeur VBA | ALT+F11 |
| Exécuter le Sub | F5 |
| Déboguer ligne par ligne | F8 |
| Arrêter l'exécution | CTRL+Pause |
| Liste des macros | ALT+F8 |
