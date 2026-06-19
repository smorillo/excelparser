# ExcelTableViewer - Exemple d'utilisation

Ce composant React permet de charger un fichier Excel depuis Docusaurus et d'afficher dynamiquement une plage de données.

## Composant réutilisable

Place le fichier `ExcelTableViewer.jsx` dans `src/components/` de ton site Docusaurus.

### Props

- `fileName` : nom du fichier Excel placé dans `static/` (ex. `data.xlsx`)
- `fileUrl` : url complète du fichier Excel (optionnelle si `fileName` est fournie)
- `sheetName` : nom de l'onglet à lire
- `headerRange` : plage d'entête, par exemple `B6:Q6`
- `contentRange` : plage de contenu, par exemple `B9:Q12`

## Exemple MDX

```mdx
import ExcelTableViewer from '@site/src/components/ExcelTableViewer';

# Tableau Excel dynamique

<ExcelTableViewer
  fileName="Document de Collecte - MAIF - service contrats.xlsx"
  sheetName="activités entrantes"
  headerRange="B6:Q6"
  contentRange="B9:Q12"
/>
```

## Notes

- Place ton fichier Excel dans le dossier `static/` de Docusaurus.
- Si ton fichier se trouve dans `static/data/`, utilise `fileName="data/mon-fichier.xlsx"`.
- Le fichier est chargé côté client via `fetch`, donc il doit être accessible depuis le navigateur.
