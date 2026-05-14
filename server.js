const express = require('express');
const cors = require('cors');
const axios = require('axios');
const low = require('lowdb');
const FileSync = require('lowdb/adapters/FileSync');

const app = express();
const PORT = 3000;

// Configurar banco de dados local
const adapter = new FileSync('db.json');
const db = low(adapter);

// Inicializar banco de dados com estrutura padrão
db.defaults({ links: [] }).write();

app.use(cors());
app.use(express.json());

// Rota para obter todos os links
app.get('/api/links', (req, res) => {
  const links = db.get('links').value();
  res.json(links);
});

// Rota para adicionar um link
app.post('/api/links', (req, res) => {
  const { url, name } = req.body;
  
  if (!url) {
    return res.status(400).json({ error: 'URL é obrigatória' });
  }

  const newLink = {
    id: Date.now(),
    url: url.startsWith('http') ? url : `https://${url}`,
    name: name || url,
    status: 'pending',
    statusCode: null,
    lastChecked: null
  };

  db.get('links').push(newLink).write();
  res.json(newLink);
});

// Rota para deletar um link
app.delete('/api/links/:id', (req, res) => {
  const id = parseInt(req.params.id);
  db.get('links').remove({ id }).write();
  res.json({ message: 'Link removido com sucesso' });
});

// Rota para verificar status de um link específico
app.get('/api/links/:id/check', async (req, res) => {
  const id = parseInt(req.params.id);
  const link = db.get('links').find({ id }).value();

  if (!link) {
    return res.status(404).json({ error: 'Link não encontrado' });
  }

  try {
    const response = await axios.get(link.url, { 
      timeout: 5000,
      validateStatus: () => true // Aceita qualquer status code
    });
    
    const isActive = response.status >= 200 && response.status < 400;
    
    db.get('links').find({ id }).assign({
      status: isActive ? 'active' : 'inactive',
      statusCode: response.status,
      lastChecked: new Date().toISOString()
    }).write();

    res.json({
      ...link,
      status: isActive ? 'active' : 'inactive',
      statusCode: response.status,
      lastChecked: new Date().toISOString()
    });
  } catch (error) {
    db.get('links').find({ id }).assign({
      status: 'inactive',
      statusCode: error.code || 'ERROR',
      lastChecked: new Date().toISOString()
    }).write();

    res.json({
      ...link,
      status: 'inactive',
      statusCode: error.code || 'ERROR',
      lastChecked: new Date().toISOString()
    });
  }
});

// Rota para verificar todos os links
app.post('/api/links/check-all', async (req, res) => {
  const links = db.get('links').value();
  const results = [];

  for (const link of links) {
    try {
      const response = await axios.get(link.url, { 
        timeout: 5000,
        validateStatus: () => true
      });
      
      const isActive = response.status >= 200 && response.status < 400;
      
      db.get('links').find({ id: link.id }).assign({
        status: isActive ? 'active' : 'inactive',
        statusCode: response.status,
        lastChecked: new Date().toISOString()
      }).write();

      results.push({
        ...link,
        status: isActive ? 'active' : 'inactive',
        statusCode: response.status,
        lastChecked: new Date().toISOString()
      });
    } catch (error) {
      db.get('links').find({ id: link.id }).assign({
        status: 'inactive',
        statusCode: error.code || 'ERROR',
        lastChecked: new Date().toISOString()
      }).write();

      results.push({
        ...link,
        status: 'inactive',
        statusCode: error.code || 'ERROR',
        lastChecked: new Date().toISOString()
      });
    }
  }

  res.json(results);
});

// Deletar todos os links inativos
app.delete('/api/links/inactive', (req, res) => {
  const inactiveLinks = db.get('links').filter({ status: 'inactive' }).value();
  db.get('links').remove({ status: 'inactive' }).write();
  res.json({ message: `${inactiveLinks.length} links inativos removidos`, removed: inactiveLinks.length });
});

app.listen(PORT, () => {
  console.log(`Servidor rodando em http://localhost:${PORT}`);
});
