const express = require('express'); // Nécessite une installation rapide : npm install express
const fs = require('fs');
const app = express();
app.use(express.json());

// 1. Sert les fichiers de votre application (HTML, CSS, images)
app.use(express.static(__dirname));

const CHEMIN_RESEAU = '\\\\PC-PRINCIPAL\\SIBERIM_DATA\\siberim_db.json';

// 2. Route pour LIRE les données sur le réseau
app.get('/api/donnees', (req, res) => {
    fs.readFile(CHEMIN_RESEAU, 'utf8', (err, data) => {
        if (err) return res.json({ erreur: "Fichier non trouvé, base vide." });
        res.json(JSON.parse(data));
    });
});

// 3. Route pour ENREGISTRER les données sur le réseau
app.post('/api/donnees', (req, res) => {
    fs.writeFile(CHEMIN_RESEAU, JSON.stringify(req.body, null, 2), (err) => {
        if (err) return res.status(500).json({ erreur: "Échec de l'écriture réseau" });
        res.json({ statut: "Succès" });
    });
});

app.listen(3000, () => console.log("Siberim tourne sur http://localhost:3000"));