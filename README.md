# Grille tarifaire EDF Reunion

Ce depot contient le classeur de travail consolide pour la grille tarifaire EDF Reunion 2020-2026, avec :

- les prix consolides par tarif et periode ;
- les plages horaires horosaisonnieres ;
- le calcul des tranches horotarifaires sur des pas de temps de 10 minutes ;
- la correspondance site, tarif et puissance souscrite selon l'historique disponible.

## Fichier principal

`outputs/grille_tarifaire/grille_tarifaire_edf_reunion_2020_2026.xlsx`

Cette version est optimisee pour l'ouverture et la navigation : les calculs de
l'onglet `Taitements` sont figes en valeurs pour eviter des centaines de
milliers de formules.

## Regenerer une version rapide

Apres modification du site selectionne ou des donnees source, lancer :

```bash
python tools/create_fast_workbook.py
```

Le script cree une copie rapide calculee sans formules lourdes.

## Notes

Les dossiers de telechargements, environnements virtuels, caches, logs et fichiers locaux sensibles sont exclus du suivi Git.
