# 🌿 Nugalma Bio — Agent Trésorerie Pro

## 🚀 Lancement en 3 étapes

```bash
# 1. Installer les dépendances
npm install

# 2. Lancer l'application
npm run dev

# 3. Ouvrir dans le navigateur
# → http://localhost:5173
```

## 📦 Prérequis
- Node.js 18+ → https://nodejs.org
- VS Code (recommandé)

## 🗂️ Structure du projet
```
nugalma-agent/
├── src/
│   ├── nugalma_agent.jsx   ← Application principale
│   ├── App.jsx             ← Point d'entrée React
│   └── main.jsx            ← Bootstrap
├── index.html
├── package.json
├── vite.config.js
├── TRESORIE.xlsx           ← Fichier de données initial
└── README.md
```

## 🧭 Onglets disponibles

| Onglet      | Description |
|-------------|-------------|
| 💬 Chat     | IA financière — posez vos questions en langage naturel |
| 📥 Import   | Glissez votre Excel mensuel → mise à jour automatique |
| 📊 Dashboard | KPIs, graphiques, alertes budget |
| 📋 Registre  | Toutes les transactions avec recherche et filtres |
| ➕ Saisie   | Ajouter manuellement dépenses et ventes |
| 📄 Rapport  | Générer PDF complet + Excel 6 feuilles |

## 📥 Import Excel mensuel
1. Allez dans l'onglet **📥 Import**
2. Glissez votre fichier `.xlsx` / `.xls` / `.csv`
3. Vérifiez l'aperçu des données détectées
4. Cliquez **"Importer et mettre à jour"**
5. Tout le tableau de bord se met à jour automatiquement !

Colonnes reconnues : Date, Montant, Client, Désignation,
Opération, Encaissement, Décaissement, Solde, Catégorie

## 💡 Conseils
- Chaque import garde une trace (historique visible)
- Les doublons sont ignorés automatiquement
- Utilisez l'onglet Rapport après chaque import pour générer votre PDF
