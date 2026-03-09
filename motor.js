// motor.js
require('dotenv').config();
const axios = require('axios');
const https = require('https');
const fs = require('fs');
const zlib = require('zlib');
const path = require('path');
const { XMLParser } = require('fast-xml-parser');
const ExcelJS = require('exceljs');

const ARQUIVO_CONTROLE = path.join(__dirname, 'controle_nsu.json');
const ARQUIVO_CONFIG = path.join(__dirname, 'config.json');
const ARQUIVO_CLIENTES = path.join(__dirname, 'clientes.json');
const ARQUIVO_DATABASE = path.join(__dirname, 'database_notas.json'); // NOVO: O Livro Caixa

const sleep = (ms) => new Promise(resolve => setTimeout(resolve, ms));
const xmlParser = new XMLParser({ ignoreAttributes: false, removeNSPrefix: true });

// --- FUNÇÕES DE APOIO ---
function limparCnpj(cnpj) { return cnpj.toString().replace(/\D/g, ''); }

function buscarNoObjeto(obj, chaveAlvo) {
    if (obj && obj[chaveAlvo] !== undefined) return obj[chaveAlvo];
    for (let k in obj) {
        if (typeof obj[k] === 'object') {
            let found = buscarNoObjeto(obj[k], chaveAlvo);
            if (found !== null) return found;
        }
    }
    return null;
}

function carregarConfiguracoes() {
    if (fs.existsSync(ARQUIVO_CONFIG)) return JSON.parse(fs.readFileSync(ARQUIVO_CONFIG, 'utf-8'));
    return { pastaCertificados: './certificados/', pastaDestino: './notas_baixadas/' };
}

function carregarClientes() {
    if (fs.existsSync(ARQUIVO_CLIENTES)) return JSON.parse(fs.readFileSync(ARQUIVO_CLIENTES, 'utf-8'));
    return [];
}

function carregarControleNSU() {
    if (fs.existsSync(ARQUIVO_CONTROLE)) return JSON.parse(fs.readFileSync(ARQUIVO_CONTROLE, 'utf-8'));
    return {};
}

function salvarControleNSU(controle) {
    fs.writeFileSync(ARQUIVO_CONTROLE, JSON.stringify(controle, null, 2));
}

// --- FUNÇÕES DO LIVRO CAIXA (DATABASE) ---
function carregarDatabase() {
    if (fs.existsSync(ARQUIVO_DATABASE)) return JSON.parse(fs.readFileSync(ARQUIVO_DATABASE, 'utf-8'));
    return {}; // Retorna um objeto onde a chave primária será a Chave de Acesso da nota
}

function salvarDatabase(db) {
    fs.writeFileSync(ARQUIVO_DATABASE, JSON.stringify(db, null, 2));
}

// --- RELATÓRIO EXCEL ---
async function gerarRelatorioExcel(cliente, config, mesAlvo, anoAlvo, notasConsolidadas, mesesExtrasCount, enviarLog) {
    // Filtra do Livro Caixa APENAS as notas do mês alvo que o utilizador pediu
    const notasDoMesAlvo = notasConsolidadas.filter(n => n.mesAno === `${mesAlvo}/${anoAlvo}`);
    
    if (notasDoMesAlvo.length === 0) {
        enviarLog(`   ⚠️ Nenhuma nota encontrada no Livro Caixa para ${mesAlvo}/${anoAlvo}. Relatório Excel não gerado.`);
        return null;
    }

    const workbook = new ExcelJS.Workbook();
    const abaResumo = workbook.addWorksheet('Resumo e Alertas');
    const abaNotas = workbook.addWorksheet('Lista de Notas');

    const prestadas = notasDoMesAlvo.filter(n => n.tipo === 'Prestadas');
    const tomadas = notasDoMesAlvo.filter(n => n.tipo === 'Tomadas');

    const totalValorPrestado = prestadas.reduce((acc, curr) => acc + curr.valor, 0);
    const totalValorTomado = tomadas.reduce((acc, curr) => acc + curr.valor, 0);

    let numerosPulados = [];
    if (prestadas.length > 0) {
        const numeros = prestadas.map(n => parseInt(n.numero)).filter(n => !isNaN(n)).sort((a, b) => a - b);
        if (numeros.length > 0) {
            for (let i = numeros[0]; i <= numeros[numeros.length - 1]; i++) {
                if (!numeros.includes(i)) numerosPulados.push(i);
            }
        }
    }

    // CONSTRÓI A ABA DE RESUMO
    abaResumo.columns = [{ width: 45 }, { width: 45 }];
    abaResumo.addRow(['📊 RELATÓRIO DE CAPTURA - MB CONTABILIDADE', '']);
    abaResumo.addRow(['Cliente:', cliente.nome]);
    abaResumo.addRow(['Competência Auditada:', `${mesAlvo}/${anoAlvo}`]);
    abaResumo.addRow(['Origem dos Dados:', 'Livro Caixa Consolidado']);
    abaResumo.addRow(['', '']);

    abaResumo.addRow(['RESUMO FINANCEIRO (MÊS ALVO)', '']);
    abaResumo.addRow(['Qtd. Notas Prestadas:', prestadas.length]);
    abaResumo.addRow(['Valor Total Prestadas:', `R$ ${totalValorPrestado.toFixed(2)}`]);
    abaResumo.addRow(['Qtd. Notas Tomadas:', tomadas.length]);
    abaResumo.addRow(['Valor Total Tomadas:', `R$ ${totalValorTomado.toFixed(2)}`]);
    abaResumo.addRow(['', '']);

    abaResumo.addRow(['⚠️ ALERTAS DO SISTEMA', '']);
    
    if (numerosPulados.length > 0) {
        abaResumo.addRow(['Notas Faltantes (Puladas):', numerosPulados.join(', ')]);
    } else if (prestadas.length > 0) {
        abaResumo.addRow(['Auditoria de Sequência:', 'Nenhuma numeração pulada identificada.']);
    } else {
        abaResumo.addRow(['Auditoria de Sequência:', 'Sem notas prestadas para auditar.']);
    }

    const chavesMesesExtras = Object.keys(mesesExtrasCount);
    if (chavesMesesExtras.length > 0) {
        abaResumo.addRow(['Notas de Outras Competências:', 'Na sessão de HOJE, o sistema capturou notas atrasadas/futuras de:']);
        chavesMesesExtras.forEach(m => {
            abaResumo.addRow([`-> Competência ${m}:`, `${mesesExtrasCount[m]} nota(s) salva(s) no Livro Caixa.`]);
        });
    } else {
        abaResumo.addRow(['Notas de Outras Competências:', 'Nenhuma nota fora do mês alvo baixada na sessão de hoje.']);
    }

    // CONSTRÓI A ABA DE NOTAS
    abaNotas.columns = [
        { header: 'Competência', key: 'comp', width: 15 },
        { header: 'Tipo', key: 'tipo', width: 15 },
        { header: 'Número (nNFSe)', key: 'num', width: 15 },
        { header: 'Valor (R$)', key: 'val', width: 15 },
        { header: 'Emitente', key: 'emit', width: 40 },
        { header: 'Tomador', key: 'toma', width: 40 },
        { header: 'Chave de Acesso', key: 'chave', width: 55 }
    ];

    notasDoMesAlvo.forEach(n => {
        abaNotas.addRow({
            comp: n.mesAno, tipo: n.tipo, num: n.numero, val: n.valor,
            emit: n.nomeEmitente, toma: n.nomeTomador, chave: n.chave
        });
    });

    const pastaRelatorio = path.join(config.pastaDestino, cliente.nome.trim(), 'Relatorios');
    if (!fs.existsSync(pastaRelatorio)) fs.mkdirSync(pastaRelatorio, { recursive: true });
    
    const caminhoExcel = path.join(pastaRelatorio, `Relatorio_${mesAlvo}-${anoAlvo}.xlsx`);
    await workbook.xlsx.writeFile(caminhoExcel);
    
    if (numerosPulados.length > 0) enviarLog(`      ⚠️ ALERTA: Faltam as notas prestadas: ${numerosPulados.join(', ')}`);
    chavesMesesExtras.forEach(m => enviarLog(`      ⚠️ ALERTA: Sessão atual baixou ${mesesExtrasCount[m]} nota(s) do mês ${m}`));
    
    return caminhoExcel;
}

// --- PROCESSAMENTO DA NOTA ---
function processarNota(nota, cliente, config) {
    try {
        const buffer = zlib.gunzipSync(Buffer.from(nota.ArquivoXml, 'base64'));
        const xmlObj = xmlParser.parse(buffer.toString('utf-8'));
        
        const dCompet = buscarNoObjeto(xmlObj, 'dCompet');
        if (!dCompet) return null;

        const partesData = dCompet.split('-'); 
        const mesAnoFormatado = `${partesData[1]}/${partesData[0]}`;
        const cnpjClienteFormatado = limparCnpj(cliente.cnpj);
        const tipo = (nota.ChaveAcesso.substring(9, 23) === cnpjClienteFormatado) ? 'Prestadas' : 'Tomadas';

        const nNFSe = buscarNoObjeto(xmlObj, 'nNFSe') || 'N/A';
        const vServ = buscarNoObjeto(xmlObj, 'vServ') || buscarNoObjeto(xmlObj, 'vLiq') || 0;
        
        const emitObj = buscarNoObjeto(xmlObj, 'emit');
        const nomeEmitente = emitObj ? (buscarNoObjeto(emitObj, 'xNome') || 'N/A') : 'N/A';
        
        const tomaObj = buscarNoObjeto(xmlObj, 'toma') || buscarNoObjeto(xmlObj, 'tomaServico');
        const nomeTomador = tomaObj ? (buscarNoObjeto(tomaObj, 'xNome') || 'N/A') : 'N/A';

        const pastaFinal = path.join(config.pastaDestino, cliente.nome.trim(), `${partesData[1]}-${partesData[0]}`, tipo);
        if (!fs.existsSync(pastaFinal)) fs.mkdirSync(pastaFinal, { recursive: true });
        fs.writeFileSync(path.join(pastaFinal, `${nota.ChaveAcesso}.xml`), buffer);

        return {
            chave: nota.ChaveAcesso,
            cnpjCliente: cnpjClienteFormatado, // Necessário para separar no Livro Caixa
            numero: nNFSe,
            valor: parseFloat(vServ),
            tipo: tipo,
            mesAno: mesAnoFormatado,
            nomeEmitente: nomeEmitente,
            nomeTomador: nomeTomador
        };
    } catch (e) { return null; }
}

// --- MOTOR PRINCIPAL ---
async function iniciarCaptura(competencia, enviarLog) {
    const [mesAlvo, anoAlvo] = competencia.split('/');
    
    let controleNSU = carregarControleNSU();
    const config = carregarConfiguracoes();
    const clientesConfigurados = carregarClientes();
    let dbNotas = carregarDatabase(); // Carrega o histórico completo de notas

    if (clientesConfigurados.length === 0) {
        return enviarLog(`❌ Nenhum cliente cadastrado. Acesse a aba 'Clientes' para adicionar.`);
    }

    enviarLog(`🚀 Iniciando auditoria para a competência: ${competencia}`);

    for (const cliente of clientesConfigurados) {
        enviarLog(`\n▶️ Processando Cliente: ${cliente.nome}`);
        
        const caminhoCertificado = path.join(config.pastaCertificados, cliente.pfx);
        if (!fs.existsSync(caminhoCertificado)) {
            enviarLog(`   ❌ Certificado não encontrado.`);
            continue; 
        }

        if (!controleNSU[cliente.cnpj]) controleNSU[cliente.cnpj] = 0;
        let nsuAtual = controleNSU[cliente.cnpj];
        let interromperBusca = false;
        let notasBaixadasHoje = 0;
        let mesesExtrasCount = {};

        try {
            const agente = new https.Agent({ pfx: fs.readFileSync(caminhoCertificado), passphrase: cliente.senha, rejectUnauthorized: true });
            const api = axios.create({ httpsAgent: agente });
            
            // FASE 1: SINCRONIZAR GOVERNO E ATUALIZAR LIVRO CAIXA
            while (!interromperBusca) {
                await sleep(1500); 
                try {
                    const resposta = await api.get(`https://adn.nfse.gov.br/contribuintes/DFe/${nsuAtual}`);
                    const dados = resposta.data;

                    if (dados.StatusProcessamento === "DOCUMENTOS_LOCALIZADOS" && dados.LoteDFe.length > 0) {
                        for (const nota of dados.LoteDFe) {
                            const extrato = processarNota(nota, cliente, config);
                            if (extrato) {
                                notasBaixadasHoje++;
                                // Atualiza ou insere a nota no Livro Caixa (usando a Chave como identificador único)
                                dbNotas[extrato.chave] = extrato; 
                                
                                if (extrato.mesAno !== `${mesAlvo}/${anoAlvo}`) {
                                    mesesExtrasCount[extrato.mesAno] = (mesesExtrasCount[extrato.mesAno] || 0) + 1;
                                }
                            }
                            nsuAtual = nota.NSU; 
                        }
                        enviarLog(`   Lendo fila do governo... (Avançando NSU)`);
                    } else {
                        interromperBusca = true; 
                    }
                } catch (apiErro) {
                    if (apiErro.response && apiErro.response.status === 404) interromperBusca = true;
                    else throw apiErro;
                }
            }

            controleNSU[cliente.cnpj] = nsuAtual;
            salvarControleNSU(controleNSU);
            salvarDatabase(dbNotas); // Guarda as alterações no disco
            
            enviarLog(`   ✅ Fila percorrida. ${notasBaixadasHoje} nova(s) nota(s) baixada(s) hoje.`);
            
            // FASE 2: GERAR RELATÓRIO DO MÊS ALVO COM BASE NO LIVRO CAIXA COMPLETO
            // Transforma o objeto do Livro Caixa numa lista (array) apenas deste cliente
            const notasDoClienteHistorico = Object.values(dbNotas).filter(n => n.cnpjCliente === limparCnpj(cliente.cnpj));
            
            await gerarRelatorioExcel(cliente, config, mesAlvo, anoAlvo, notasDoClienteHistorico, mesesExtrasCount, enviarLog);
            if(notasDoClienteHistorico.filter(n => n.mesAno === `${mesAlvo}/${anoAlvo}`).length > 0){
                 enviarLog(`   📊 Excel consolidado gerado com sucesso!`);
            }

        } catch (erro) {
            enviarLog(`   ❌ Falha Crítica: ${erro.message}`);
        }
    }
    enviarLog(`\n🎉 PROCESSO DA SESSÃO FINALIZADO!`);
}

module.exports = { iniciarCaptura };