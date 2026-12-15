# Pronos PMU — projet complet

Pronostics hippiques du jour (partants, cotes, classement, paris et combinaisons) à partir des données du PMU.
Indicatif uniquement : aucun gain n'est garanti. Jouer comporte des risques (endettement, isolement, dépendance) — 09 74 75 13 13 (appel non surtaxé). Interdit aux mineurs.

## Contenu

| Élément | Rôle |
|---|---|
| `index.html`, `manifest.webmanifest`, `sw.js`, `icon-*.png` | Application web installable (GitHub Pages) |
| `paris-core.js` | Moteur d'analyse des paris (utilisé par la page, l'APK et `paris.js`) |
| `generer.js` | Script Node : charge programme, partants et cotes du PMU et écrit `courses.json` |
| `paris.js` | Script Node : analyse tous les paris de chaque course et écrit `paris.json` |
| `.github/workflows/jour.yml` | GitHub Actions : lance `generer.js` puis `paris.js` chaque matin (et à la demande) |
| `courses.json`, `paris.json` | Données du jour (écrasées à chaque exécution) |
| `android/` | Projet Android Studio (application native qui interroge le PMU en direct) |
| `excel/` | Classeur Excel + macro VBA `Generer.bas` (version simple, sans les paris combinés) |

## 1. Application web (GitHub Pages)

1. Déposez tout le contenu de ce dossier à la racine du dépôt (y compris `.github` et `.nojekyll`).
2. **Settings > Pages** : *Deploy from a branch*, branche `main`, dossier `/ (root)`.
3. **Actions > Courses du jour > Run workflow** (la première fois, puis c'est automatique chaque matin).
4. Ouvrez `https://VOTRE-PSEUDO.github.io/NOM-DU-DEPOT/` et touchez **Générer les courses du jour**.

Les non-partants sont exclus et les cotes figées au moment de la dernière exécution du workflow
(pour plus souvent : remplacez la ligne `cron` par `*/30 5-18 * * *`).

## 2. Paris analysés

Simple gagnant, simple placé, couplé gagnant / ordre / placé, 2 sur 4, trio, tiercé, quarté+ et quinté+ (ordre et désordre),
avec plusieurs formules (nombre de chevaux joués) et le nombre de combinaisons correspondant.
Les paris retenus pour chaque course sont ceux que le PMU annonce ; s'il ne les annonce pas, une liste estimée est utilisée
(`node paris.js --tous` pour tout étudier).

Pour chaque formule : réussite estimée, rapport probable pour 1 € si la combinaison gagne, et **indice** = gain moyen espéré pour 1 € misé.
Le « pari le plus intéressant » est celui d'indice maximal parmi ceux réussis au moins 4 fois sur 100.
L'indice est presque toujours inférieur à 1 (prélèvement de l'organisateur, 25 à 30 % supposés) : il classe les paris du moins défavorable au plus défavorable,
il ne désigne pas un pari rentable. Le modèle (cotes corrigées par forme et gains) n'a pas été validé sur des résultats passés.
Réglages dans `paris-core.js` (`CFG` et `PARIS`).

## 3. Application Android

Voir `android/LISEZMOI.txt` : ouvrir `android/` dans Android Studio, *Build > Build APK(s)*.
L'application interroge directement le PMU (pas de blocage CORS) et calcule les paris sur le téléphone.

## 4. Excel

`excel/` : enregistrer le classeur en `.xlsm`, importer `Generer.bas`, lancer `CreerBouton`, puis cliquer sur GENERER.
