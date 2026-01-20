const express = require('express');
const sqlite3 = require('sqlite3').verbose();
const ExcelJS = require('exceljs');
const cors = require('cors');
const path = require('path');

const app = express();
app.use(express.json());
app.use(cors());

// --- CONFIGURATION DE LA BASE DE DONNÉES SAS AUTO ---
const db = new sqlite3.Database('./sas_auto.db');

db.serialize(() => {
    // Création de la table des pièces si elle n'existe pas
    db.run("CREATE TABLE IF NOT EXISTS pieces (id INTEGER PRIMARY KEY AUTOINCREMENT, nom TEXT, marque TEXT, prix REAL)");
    // Création de la table des commandes si elle n'existe pas
    db.run("CREATE TABLE IF NOT EXISTS commandes (id INTEGER PRIMARY KEY AUTOINCREMENT, client TEXT, piece_id INTEGER, date TEXT)");
});

// --- ROUTES ---

// 1. Sert la page d'accueil (votre fichier index.html)
app.get('/', (req, res) => {
    res.sendFile(path.join(__dirname, 'index.html'));
});

// 2. Ajouter une pièce (Espace Admin)
app.post('/admin/ajouter', (req, res) => {
    const { nom, marque, prix } = req.body;
    const query = "INSERT INTO pieces (nom, marque, prix) VALUES (?, ?, ?)";
    db.run(query, [nom, marque, prix], function(err) {
        if (err) return res.status(500).json({ error: err.message });
        res.json({ id: this.lastID, message: "Pièce enregistrée !" });
    });
});

// 3. Passer une commande (Espace Client)
app.post('/commander', (req, res) => {
    const { client, piece_id } = req.body;
    const date = new Date().toLocaleString('fr-FR');
    const query = "INSERT INTO commandes (client, piece_id, date) VALUES (?, ?, ?)";
    db.run(query, [client, piece_id, date], function(err) {
        if (err) return res.status(500).json({ error: err.message });
        res.json({ message: "Commande enregistrée chez SAS AUTO" });
    });
});

// 4. Exporter les commandes en Excel (Espace Admin)
app.get('/admin/export-excel', (req, res) => {
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('Ventes SAS AUTO');

    sheet.columns = [
        { header: 'ID Commande', key: 'id', width: 15 },
        { header: 'Nom Client', key: 'client', width: 25 },
        { header: 'ID Pièce', key: 'piece_id', width: 15 },
        { header: 'Date', key: 'date', width: 25 }
    ];

    db.all("SELECT * FROM commandes", [], async (err, rows) => {
        if (err) return res.status(500).send(err.message);
        rows.forEach(row => sheet.addRow(row));
        
        res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
        res.setHeader('Content-Disposition', 'attachment; filename=commandes_SAS_AUTO.xlsx');
        
        await workbook.xlsx.write(res);
        res.end();
    });
});

// Lancement du serveur
const PORT = process.env.PORT || 3000;
app.listen(PORT, () => {
    console.log(`Serveur SAS AUTO actif sur le port ${PORT}`);
});