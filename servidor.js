// servidor.js
const express = require('express');
const fs = require('fs');
const path = require('path');
const { iniciarCaptura } = require('./motor');

const app = express();
app.use(express.json());
app.use(express.static('public'));

// Arquivos de Banco de Dados Locais
const ARQUIVO_CONFIG = path.join(__dirname, 'config.json');
const ARQUIVO_CLIENTES = path.join(__dirname, 'clientes.json');
const ARQUIVO_CONTROLE = path.join(__dirname, 'controle_nsu.json');

// --- FUNÇÕES DE APOIO ---
function lerJson(caminho, padrao) {
    if (fs.existsSync(caminho)) return JSON.parse(fs.readFileSync(caminho, 'utf-8'));
    return padrao;
}

function salvarJson(caminho, dados) {
    fs.writeFileSync(caminho, JSON.stringify(dados, null, 2));
}

// --- ROTAS DE CONFIGURAÇÃO ---
app.get('/api/config', (req, res) => {
    res.json(lerJson(ARQUIVO_CONFIG, { pastaCertificados: './certificados/', pastaDestino: './notas_baixadas/' }));
});

app.post('/api/config', (req, res) => {
    salvarJson(ARQUIVO_CONFIG, req.body);
    res.json({ sucesso: true, mensagem: "Configurações salvas com sucesso!" });
});

// --- ROTAS DE CLIENTES ---
app.get('/api/clientes', (req, res) => {
    res.json(lerJson(ARQUIVO_CLIENTES, []));
});

app.post('/api/clientes', (req, res) => {
    const clientes = lerJson(ARQUIVO_CLIENTES, []);
    clientes.push(req.body); 
    salvarJson(ARQUIVO_CLIENTES, clientes);
    res.json({ sucesso: true, mensagem: "Cliente cadastrado com sucesso!" });
});

// Editar Cliente
app.put('/api/clientes/:cnpj', (req, res) => {
    const cnpjAntigo = req.params.cnpj;
    let clientes = lerJson(ARQUIVO_CLIENTES, []);
    const index = clientes.findIndex(c => c.cnpj === cnpjAntigo);
    if (index !== -1) {
        clientes[index] = req.body;
        salvarJson(ARQUIVO_CLIENTES, clientes);
        res.json({ sucesso: true, mensagem: "Cliente atualizado!" });
    } else {
        res.status(404).json({ erro: "Cliente não encontrado." });
    }
});

// Excluir Cliente
app.delete('/api/clientes/:cnpj', (req, res) => {
    const cnpjParam = req.params.cnpj;
    let clientes = lerJson(ARQUIVO_CLIENTES, []);
    clientes = clientes.filter(c => c.cnpj !== cnpjParam);
    salvarJson(ARQUIVO_CLIENTES, clientes);
    res.json({ sucesso: true, mensagem: "Cliente removido com sucesso!" });
});

// --- ROTAS DE NSU ---
app.get('/api/nsu', (req, res) => {
    res.json(lerJson(ARQUIVO_CONTROLE, {}));
});

app.post('/api/nsu/reset', (req, res) => {
    const { cnpj } = req.body;
    let controle = lerJson(ARQUIVO_CONTROLE, {});
    controle[cnpj] = 0; 
    salvarJson(ARQUIVO_CONTROLE, controle);
    res.json({ sucesso: true, mensagem: "Fila NSU zerada." });
});

// --- ROTA DE LOGS (SSE) E MOTOR ---
let clientesSSE = [];

app.get('/api/logs', (req, res) => {
    res.setHeader('Content-Type', 'text/event-stream');
    res.setHeader('Cache-Control', 'no-cache');
    res.setHeader('Connection', 'keep-alive');
    clientesSSE.push(res);
    req.on('close', () => { clientesSSE = clientesSSE.filter(c => c !== res); });
});

function enviarLogParaInterface(mensagem) {
    console.log(mensagem);
    clientesSSE.forEach(cliente => cliente.write(`data: ${mensagem}\n\n`));
}

app.post('/api/capturar', async (req, res) => {
    const { competencia } = req.body;
    if (!competencia) return res.status(400).json({ erro: "Competência não informada." });
    
    res.json({ status: "Iniciando captura..." });
    try {
        await iniciarCaptura(competencia, enviarLogParaInterface);
    } catch (erro) {
        enviarLogParaInterface(`❌ Erro no motor: ${erro.message}`);
    }
});

const PORTA = 3000;
app.listen(PORTA, () => {
    console.log(`🚀 Servidor Web a rodar! Acesse: http://localhost:${PORTA}`);
});