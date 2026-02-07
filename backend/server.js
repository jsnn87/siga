require('dotenv').config();

const express = require('express');
const mysql = require('mysql2');
const cors = require('cors');
const nodemailer = require('nodemailer');
const crypto = require('crypto');
const moment = require('moment');
const jwt = require('jsonwebtoken');
const bodyParser = require('body-parser');
const axios = require('axios');
const multer = require('multer');
const path = require('path');
const fs = require('fs');
const WebSocket = require('ws');
const http = require('http');
const cron = require('node-cron');
const upload = multer({ storage: multer.memoryStorage() });
const csv = require('csv-parser');
const xlsx = require('xlsx');
const { execFile } = require('child_process');
const bcrypt = require('bcrypt');
const PDFDocument = require('pdfkit');

/* ---------------------------------------------------------- */
/* 1. CONFIGURAÇÕES GLOBAIS E VARIÁVEIS DE AMBIENTE              */
/* ---------------------------------------------------------- */
const PORT = process.env.PORT || 5004;
const JWT_SECRET = process.env.JWT_SECRET || 'sua_super_secreta_chave_jwt_aqui_1234567890abcdefg';
const BASE_HREF = '/lean_web';

// Caminho para o executável do scanner no SERVIDOR
const SCANNER_DIR = 'C:\\projeto\\siga\\assets\\biometria';
const SCANNER_PATH = 'C:\\projeto\\siga\\assets\\biometria\\enrol.exe';

console.log("[SERVER] Configuração de Biometria:");
console.log("   > Executável:", SCANNER_PATH);
/* ---------------------------------------------------------- */
/* 2. CONFIGURAÇÃO DO BANCO DE DATOS (POOL)                      */
/* ---------------------------------------------------------- */

// Usando um Pool de Conexões para mais resiliência e performance
const db = mysql.createPool({
    connectionLimit: 10, // Limite de conexões simultâneas
    host: process.env.DB_HOST || '10.109.0.12',
    user: process.env.DB_USER || 'app.lean',
    password: process.env.DB_PASSWORD || 'Lean@DaSSU1028',
    database: process.env.DB_NAME || 'apps_lean',
    port: process.env.DB_PORT || 3306,
    charset: 'utf8mb4',
    waitForConnections: true,
    queueLimit: 0

});
/* ---------------------------------------------------------- */
/* 3. CONFIGURAÇÃO DO NODEMAILER E AUXILIARES                   */
/* ---------------------------------------------------------- */

const transporter = nodemailer.createTransport({
    host: process.env.SMTP_HOST || '192.168.0.50',
    port: process.env.SMTP_PORT || 6025,
    secure: false,
    ignoreTLS: true, // Adiciona esta linha para ignorar completamente o TLS
});
function parseExcelDate(value) {
    if (value === null || value === undefined || value === '') return null;
    if (typeof value === 'number' && value > 0) {
        const excelDate = new Date(Date.UTC(0, 0, value - 1));
        if (moment(excelDate).isValid()) return moment(excelDate).format('YYYY-MM-DD');
    }
    const valueAsString = String(value).trim();
    const momentDate = moment(valueAsString, ['DD/MM/YYYY', 'YYYY-MM-DD'], true);
    if (momentDate.isValid()) return momentDate.format('YYYY-MM-DD');
    return null;
}
function gerarRelatorioPDF(acoes) {
    return new Promise((resolve, reject) => {
        try {
            // Cria o documento usando buffer
            const doc = new PDFDocument({ margin: 30, size: 'A4', layout: 'landscape' });
            let buffers = [];

            doc.on('data', buffers.push.bind(buffers));
            doc.on('end', () => resolve(Buffer.concat(buffers)));
            doc.on('error', (err) => reject(err));

            // --- CABEÇALHO ---
            doc.font('Helvetica-Bold').fontSize(18).text('Relatório de Plano de Ação', { align: 'center' });
            doc.fontSize(10).fillColor('grey').text(`Gerado em: ${moment().format('DD/MM/YYYY HH:mm')}`, { align: 'center' });
            doc.moveDown();

            // --- TABELA MANUAL (Simples e Eficiente) ---
            const tableTop = 100;
            const itemHeight = 20; // Altura base da linha
            let position = tableTop;

            // Definição das Colunas (Posição X)
            const colX = { id: 30, marca: 60, oque: 120, quem: 450, prazo: 620, status: 700 };
            
            // Desenhar Cabeçalho da Tabela
            doc.font('Helvetica-Bold').fontSize(10).fillColor('black');
            
            // Fundo do cabeçalho
            doc.rect(20, position - 5, 780, 20).fill('#eeeeee');
            doc.fillColor('black'); // Restaura cor do texto

            doc.text('ID', colX.id, position);
            doc.text('Marca', colX.marca, position);
            doc.text('O Quê / Como', colX.oque, position);
            doc.text('Quem', colX.quem, position);
            doc.text('Prazo', colX.prazo, position);
            doc.text('Status', colX.status, position);

            // Desenhar Linha separadora
            doc.moveTo(20, position + 15).lineTo(800, position + 15).stroke();
            
            position += 25; // Pula para a primeira linha de dados

            // --- DADOS ---
            doc.font('Helvetica').fontSize(9);

            acoes.forEach((acao, i) => {
                // Verifica quebra de página
                if (position > 500) {
                    doc.addPage({ margin: 30, size: 'A4', layout: 'landscape' });
                    position = 50;
                }

                // Alterna cor de fundo da linha (zebra)
                if (i % 2 === 0) {
                    doc.rect(20, position - 5, 780, itemHeight + 10).fill('#f9f9f9');
                    doc.fillColor('black');
                }

                // ID
                doc.text(acao.id.toString(), colX.id, position);
                
                // Marca
                doc.text(acao.marcas || '-', colX.marca, position, { width: 50, ellipsis: true });

                // O Quê / Como (Multilinha)
                doc.text(`O Quê: ${acao.o_que}`, colX.oque, position, { width: 320 });
                // Adiciona o "Como" logo abaixo se houver espaço, ou na mesma célula
                
                // Quem
                doc.text(acao.quem, colX.quem, position, { width: 160, ellipsis: true });

                // Prazo
                doc.text(moment(acao.quando).format('DD/MM/YYYY'), colX.prazo, position);

                // Status
                const statusColor = acao.status === 'Concluído' ? 'green' : (acao.status === 'Atrasado' ? 'red' : 'black');
                doc.fillColor(statusColor).text(acao.status, colX.status, position);
                doc.fillColor('black'); // Reset

                // Linha fina separadora
                doc.moveTo(20, position + 25).lineTo(800, position + 25).lineWidth(0.5).strokeColor('#cccccc').stroke();

                position += 35; // Espaço para a próxima linha
            });

            // Finaliza o documento
            doc.end();

        } catch (error) {
            reject(error);
        }
    });
}
/* ---------------------------------------------------------- */
/* 4. MIDDLEWARES E CONTROLE DE CACHE                           */
/* ---------------------------------------------------------- */

const app = express();
app.use(cors());

app.use((req, res, next) => {
    const filesToNotCache = ['/index.html', '/flutter_bootstrap.js', '/service-worker.js', '/manifest.json'];
    if (filesToNotCache.some(file => req.url.includes(file)) || req.url.includes(BASE_HREF)) {
        res.setHeader('Cache-Control', 'no-store, no-cache, must-revalidate, proxy-revalidate');
        res.setHeader('Pragma', 'no-cache');
        res.setHeader('Expires', '0');
    }
    next();
});
// Limite de tamanho para uploads e JSON
app.use(express.json({ limit: '50mb' }));
app.use(express.urlencoded({ limit: '50mb', extended: true }));

/* ---------------------------------------------------------- */
/* 5. MIDDLEWARES DE AUTENTICAÇÃO E SEGURANÇA                 */
/* ---------------------------------------------------------- */

/* --- Ajuste no Middleware de Autenticação --- */
const authenticateToken = (req, res, next) => {
    const authHeader = req.headers['authorization'];
    const token = authHeader && authHeader.split(' ')[1];

    if (!token) return res.status(401).json({ error: 'Token não fornecido.' });

    // CORREÇÃO: Utilizar a constante local JWT_SECRET que contém o fallback seguro
    jwt.verify(token, JWT_SECRET, (err, user) => {
        if (err) {
            console.error("Erro JWT:", err.message);
            return res.status(403).json({ error: 'Token inválido.' });
        }
        req.user = user;
        next();
    });
};
// ✅ NOVO: Middleware para autenticar apenas administradores
const authenticateAdmin = (req, res, next) => {
    // Este middleware deve ser usado *depois* do authenticateToken
    if (!req.user || !req.user.is_admin) {
        return res.status(403).json({ error: 'Acesso negado. Rota apenas para administradores.' });
    }
    next();
};
// Middleware para verificar se o usuário pode gerenciar outros usuários
const authenticateCanManageUsers = (req, res, next) => {
    if (!req.user || !req.user.pode_gerenciar_usuarios) {
        return res.status(403).json({ error: 'Acesso negado. Requer permissão para gerenciar usuários.' });
    }
    next();
};
// Middleware para verificar se o usuário pode gerenciar permissões
const authenticateCanManagePermissions = (req, res, next) => {
    if (!req.user || !req.user.pode_gerenciar_permissoes) {
        return res.status(403).json({ error: 'Acesso negado. Requer permissão para gerenciar permissões.' });
    }
    next();
};

/* ---------------------------------------------------------- */
/* 6. FUNÇÃO DE BIOMETRIA (ENROL.EXE)                          */
/* ---------------------------------------------------------- */

function verifyBiometry(templateCapturado, templateBanco) {
    return new Promise((resolve) => {
        // Limpeza e validação básica das strings
        const t1 = String(templateCapturado || '').replace(/[^0-9A-Fa-f]/g, "").toUpperCase();
        const t2 = String(templateBanco || '').replace(/[^0-9A-Fa-f]/g, "").toUpperCase();

        if (t1.length < 50 || t2.length < 50) {
            resolve(false); // Template inválido/curto demais
            return;
        }

        if (t1 === t2) {
            resolve(true); // Atalho: Se forem strings idênticas, é a mesma digital
            return;
        }

        // Executa: enrol.exe [HEX_LEITOR] [HEX_BANCO]
        // O cwd é importante para carregar as DLLs da pasta correta
        execFile(SCANNER_PATH, [t1, t2], { cwd: SCANNER_DIR }, (error, stdout, stderr) => {
            if (error) {
                // Se o .exe crashar (ex: falta DLL), loga e retorna false
                // console.error(`[BIO-ERROR] Falha ao executar comparação: ${error.message}`);
                resolve(false);
                return;
            }

            // Lê o que o enrol.exe respondeu (true ou false)
            const resultado = stdout.toString().trim().toLowerCase();

            if (resultado.includes('true')) {
                resolve(true);
            } else {
                resolve(false);
            }
        });
    });
}

/* ---------------------------------------------------------- */
/* 7. CONFIGURAÇÃO DO MULTER (UPLOAD DE ARQUIVOS)             */
/* ---------------------------------------------------------- */

const createStorage = (folder, prefix) => multer.diskStorage({
    destination: function (req, file, cb) {
        const uploadPath = path.join(__dirname, 'uploads', folder);
        if (!fs.existsSync(uploadPath)) fs.mkdirSync(uploadPath, { recursive: true });
        cb(null, uploadPath);
    },
    filename: function (req, file, cb) {
        cb(null, prefix + '-' + Date.now() + path.extname(file.originalname));
    }
});
const storageUsuarios = multer.diskStorage({
    destination: function (req, file, cb) {
        const uploadPath = path.join(__dirname, 'uploads', 'user_fotos'); // Caminho específico para usuários
        if (!fs.existsSync(uploadPath)) {
            fs.mkdirSync(uploadPath, { recursive: true });
        }
        cb(null, uploadPath);
    },
    filename: function (req, file, cb) {
        cb(null, 'user-' + Date.now() + path.extname(file.originalname));
    }
}); const uploadUsuarios = multer({ storage: storageUsuarios });

const storageResponsaveis = multer.diskStorage({
    destination: function (req, file, cb) {
        const uploadPath = path.join(__dirname, 'uploads', 'responsaveis_fotos'); // Caminho específico para responsáveis
        if (!fs.existsSync(uploadPath)) {
            fs.mkdirSync(uploadPath, { recursive: true });
        }
        cb(null, uploadPath);
    },
    filename: function (req, file, cb) {
        cb(null, 'resp-' + Date.now() + path.extname(file.originalname));
    }
}); const uploadResponsaveis = multer({ storage: storageResponsaveis });

const storageMarcaModelo = multer.diskStorage({
    destination: function (req, file, cb) {
        const uploadPath = path.join(__dirname, 'uploads', 'marca_modelo_fotos'); // Caminho específico para fotos de marca/modelo
        if (!fs.existsSync(uploadPath)) {
            fs.mkdirSync(uploadPath, { recursive: true });
        }
        cb(null, uploadPath);
    },
    filename: function (req, file, cb) {
        // Gera um nome de arquivo único para a foto da marca/modelo
        cb(null, 'marca_modelo-' + Date.now() + path.extname(file.originalname));
    }
}); const uploadMarcaModelo = multer({ storage: storageMarcaModelo });

const storageAvaliacaoCalce = multer.diskStorage({
    destination: function (req, file, cb) {
        const uploadPath = path.join(__dirname, 'uploads', 'calce_avaliacao_fotos'); // Caminho específico para fotos de avaliação
        if (!fs.existsSync(uploadPath)) {
            fs.mkdirSync(uploadPath, { recursive: true });
        }
        cb(null, uploadPath);
    },
    filename: function (req, file, cb) {
        // Gera um nome de arquivo único para a foto da avaliação
        cb(null, 'calce-aval-' + Date.now() + '-' + file.fieldname + path.extname(file.originalname));
    }
}); const uploadAvaliacaoCalce = multer({ storage: storageAvaliacaoCalce });

const storageGaspea = multer.diskStorage({
    destination: function (req, file, cb) {
        const uploadPath = path.join(__dirname, 'uploads', 'gaspea_fotos');
        if (!fs.existsSync(uploadPath)) {
            fs.mkdirSync(uploadPath, { recursive: true });
        }
        cb(null, uploadPath);
    },
    filename: function (req, file, cb) {
        cb(null, 'gaspea-' + Date.now() + path.extname(file.originalname));
    }
}); const uploadGaspea = multer({ storage: storageGaspea });

const storageModelo = multer.diskStorage({
    destination: function (req, file, cb) {
        const uploadPath = path.join(__dirname, 'uploads', 'modelo_fotos');
        if (!fs.existsSync(uploadPath)) {
            fs.mkdirSync(uploadPath, { recursive: true });
        }
        cb(null, uploadPath);
    },
    filename: function (req, file, cb) {
        cb(null, 'modelo-' + Date.now() + path.extname(file.originalname));
    }
}); const uploadModelo = multer({ storage: storageModelo });

const storageMarca = multer.diskStorage({
    destination: function (req, file, cb) {
        const uploadPath = path.join(__dirname, 'uploads', 'marca_fotos');
        if (!fs.existsSync(uploadPath)) {
            fs.mkdirSync(uploadPath, { recursive: true });
        }
        cb(null, uploadPath);
    },
    filename: function (req, file, cb) {
        cb(null, 'marca-' + Date.now() + path.extname(file.originalname));
    }
}); const uploadMarca = multer({ storage: storageMarca });

const storageSexo = multer.diskStorage({
    destination: function (req, file, cb) {
        const uploadPath = path.join(__dirname, 'uploads', 'sexo_fotos');
        if (!fs.existsSync(uploadPath)) {
            fs.mkdirSync(uploadPath, { recursive: true });
        }
        cb(null, uploadPath);
    },
    filename: function (req, file, cb) {
        cb(null, 'sexo-' + Date.now() + path.extname(file.originalname));
    }
}); const uploadSexo = multer({ storage: storageSexo });

const storageGroups = multer.diskStorage({
    destination: function (req, file, cb) {
        const uploadPath = path.join(__dirname, 'uploads', 'group_fotos'); // Caminho específico para grupos
        if (!fs.existsSync(uploadPath)) {
            fs.mkdirSync(uploadPath, { recursive: true });
        }
        cb(null, uploadPath);
    },
    filename: function (req, file, cb) {
        cb(null, 'group-' + Date.now() + path.extname(file.originalname));
    }
}); const uploadGroups = multer({ storage: storageGroups });

const storageChat = multer.diskStorage({
    destination: function (req, file, cb) {
        const uploadPath = path.join(__dirname, 'uploads', 'chat_files'); // Caminho específico para arquivos de chat
        if (!fs.existsSync(uploadPath)) {
            fs.mkdirSync(uploadPath, { recursive: true });
        }
        cb(null, uploadPath);
    },
    filename: function (req, file, cb) {
        // Gera um nome único para o arquivo
        cb(null, 'chat-' + Date.now() + path.extname(file.originalname));
    }
}); const uploadChat = multer({ storage: storageChat });

const storageOperacoes = multer.diskStorage({
    destination: function (req, file, cb) {
        const dir = path.join(__dirname, 'uploads', 'operacoes_fotos');

        // LOG 1: Verificando se a pasta está sendo criada
        console.log(`[MULTER] Verificando pasta de destino: ${dir}`);

        if (!fs.existsSync(dir)) {
            console.log(`[MULTER] Pasta não existia, criando...`);
            fs.mkdirSync(dir, { recursive: true });
        }
        cb(null, dir);
    },
    filename: function (req, file, cb) {
        const uniqueSuffix = Date.now() + '-' + Math.round(Math.random() * 1E9);
        const nomeArquivo = 'op-' + uniqueSuffix + path.extname(file.originalname);

        // LOG 2: Nome do arquivo gerado
        console.log(`[MULTER] Nome do arquivo gerado: ${nomeArquivo}`);

        cb(null, nomeArquivo);
    }
}); const uploadOperacoes = multer({ storage: storageOperacoes });

const storageTiChecklist = multer.diskStorage({
    destination: function (req, file, cb) {
        const uploadPath = path.join(__dirname, 'uploads', 'ti_checklist_fotos'); // Novo diretório
        if (!fs.existsSync(uploadPath)) {
            fs.mkdirSync(uploadPath, { recursive: true });
        }
        cb(null, uploadPath);
    },
    filename: function (req, file, cb) {
        cb(null, 'ti-check-' + Date.now() + path.extname(file.originalname));
    }
}); const uploadTiChecklist = multer({ storage: storageTiChecklist });

const storageTiTipos = multer.diskStorage({
    destination: function (req, file, cb) {
        const uploadPath = path.join(__dirname, 'uploads', 'ti_checklist_tipos_fotos');
        if (!fs.existsSync(uploadPath)) {
            fs.mkdirSync(uploadPath, { recursive: true });
        }
        cb(null, uploadPath);
    },
    filename: function (req, file, cb) {
        cb(null, 'ti-tipo-' + Date.now() + path.extname(file.originalname));
    }
}); const uploadTiTipos = multer({ storage: storageTiTipos });

const storageTiResp = multer.diskStorage({
    destination: function (req, file, cb) {
        const uploadPath = path.join(__dirname, 'uploads', 'ti_resp_fotos');
        if (!fs.existsSync(uploadPath)) {
            fs.mkdirSync(uploadPath, { recursive: true });
        }
        cb(null, uploadPath);
    },
    filename: function (req, file, cb) {
        cb(null, 'ti-resp-' + Date.now() + path.extname(file.originalname));
    }
}); const uploadTiResp = multer({ storage: storageTiResp });

const storageInventario = multer.diskStorage({
    destination: function (req, file, cb) {
        // Define a pasta: uploads/ti_equipamentos_fotos
        const uploadPath = path.join(__dirname, 'uploads', 'ti_equipamentos_fotos');

        // Cria a pasta se não existir
        if (!fs.existsSync(uploadPath)) {
            fs.mkdirSync(uploadPath, { recursive: true });
        }
        cb(null, uploadPath);
    },
    filename: function (req, file, cb) {
        // Nome do arquivo: ti-eq-TIMESTAMP.ext
        cb(null, 'ti-eq-' + Date.now() + path.extname(file.originalname));
    }
}); const uploadInventario = multer({ storage: storageInventario });

const storageChecklist = multer.diskStorage({
    destination: (req, file, cb) => {
        cb(null, uploadDirChecklist);
    },
    filename: (req, file, cb) => {
        const uniqueSuffix = Date.now() + '-' + Math.round(Math.random() * 1E9);
        const ext = path.extname(file.originalname);
        cb(null, 'evidencia-' + uniqueSuffix + ext);
    }
}); const uploadChecklistEvidencias = multer({ storage: storageChecklist });

const avaliacaoPhotoFields = [
    { name: 'foto_1_1', maxCount: 1 }, { name: 'foto_1_2', maxCount: 1 }, { name: 'foto_1_3', maxCount: 1 },
    { name: 'foto_2_1', maxCount: 1 }, { name: 'foto_2_2', maxCount: 1 }, { name: 'foto_2_3', maxCount: 1 },
    { name: 'foto_3_1', maxCount: 1 }, { name: 'foto_3_2', maxCount: 1 }, { name: 'foto_3_3', maxCount: 1 }
];
const uploadDirChecklist = 'uploads/checklist_evidencias/';
if (!fs.existsSync(uploadDirChecklist)) {
    fs.mkdirSync(uploadDirChecklist, { recursive: true });
}

// Rota do CanvasKit com Headers para WebAssembly
app.use(`${BASE_HREF}/canvaskit`, express.static(path.join(__dirname, 'public', 'canvaskit'), {
    setHeaders: (res, filePath) => {
        if (filePath.endsWith('.wasm')) {
            res.set('Content-Type', 'application/wasm');
            res.set('X-Content-Type-Options', 'nosniff');
        }
    }
}));

app.use('/uploads', express.static(path.join(__dirname, 'uploads')));
app.use(BASE_HREF, express.static(path.join(__dirname, 'public')));

/**
 * ✅ SOLUÇÃO DEFINITIVA PARA NODE v22: 
 * Uso de Expressão Regular Literal para capturar a rota base e qualquer sub-rota.
 * Isso ignora as restrições de string do path-to-regexp.
 */
app.get(new RegExp(`^${BASE_HREF}($|/.*)`), (req, res) => {
    res.sendFile(path.join(__dirname, 'public', 'index.html'));
});

/* ---------------------------------------------------------- */
/* 7. CONFIGURAÇÃO WEBSOCKET (Configuração do WebSocket)             */
/* ---------------------------------------------------------- */

const server = http.createServer(app);
const wss = new WebSocket.Server({ server });
const connectedClients = new Map();

function broadcastOnlineUsersList() {
    // Pega os IDs (chaves) do mapa. Ex: [1, 25, 40]
    const onlineUsers = Array.from(connectedClients.keys());

    const message = JSON.stringify({
        type: 'ONLINE_USERS_LIST',
        users: onlineUsers // O Flutter lerá isso em data['users']
    });

    // Envia para todos os sockets abertos no servidor
    wss.clients.forEach((client) => {
        if (client.readyState === WebSocket.OPEN) {
            client.send(message);
        }
    });
}

wss.on('connection', (ws) => {
    console.log('[WEBSOCKET]: Novo cliente tentando se conectar...');

    ws.on('message', (message) => {
        try {
            const data = JSON.parse(message);

            // --- 1. LÓGICA DE AUTENTICAÇÃO ---
            if (data.type === 'authenticate' && data.token) {
                jwt.verify(data.token, JWT_SECRET, (err, user) => {
                    // Logs de Diagnóstico
                    console.log("-----------------------------------------");
                    
                    if (err) {
                        console.error('[WEBSOCKET AUTH]: Token inválido/expirado. Fechando.');
                        ws.close();
                        return;
                    }

                    if (!user || !user.id) {
                        console.error('[WEBSOCKET AUTH]: Token sem ID de usuário.');
                        ws.close();
                        return;
                    }

                    // Verifica Bloqueio no Banco
                    const checkBlockedQuery = 'SELECT is_blocked, nome FROM user_login WHERE id = ?';
                    db.query(checkBlockedQuery, [user.id], (dbErr, dbResults) => {
                        if (dbErr || dbResults.length === 0) {
                            console.error(`[WEBSOCKET AUTH]: ID ${user.id} não encontrado no DB.`);
                            ws.close();
                            return;
                        }

                        if (dbResults[0].is_blocked) {
                            console.log(`[WEBSOCKET AUTH]: Usuário BLOQUEADO ID ${user.id}.`);
                            ws.close();
                            return;
                        }

                        const userId = parseInt(user.id, 10);
                        const userName = dbResults[0].nome;
                        
                        console.log(`[WEBSOCKET AUTH]: ID ${userId} (${userName}) autenticado.`);

                        // Adiciona ao Mapa de Conectados
                        if (!connectedClients.has(userId)) {
                            connectedClients.set(userId, new Set());
                        }
                        connectedClients.get(userId).add(ws);
                        
                        // Vincula ID ao socket para usar no 'close'
                        ws.userId = userId;

                        // Log de conexões
                        let totalConnections = 0;
                        connectedClients.forEach(c => totalConnections += c.size);
                        console.log(`[WEBSOCKET MAP]: Total Sockets: ${totalConnections}. Usuários Únicos Online: ${connectedClients.size}`);

                        // 1. Confirma conexão para o próprio usuário
                        ws.send(JSON.stringify({ type: 'authenticated', message: 'Conectado com sucesso.' }));

                        // 2. Avisa TODOS que este usuário entrou (para pintar a bolinha verde nos outros)
                        broadcastOnlineUsersList();
                    });
                });
            } 
            // --- 2. LÓGICA DE CHAT ---
            else if (data.type === 'CHAT_MESSAGE' && data.payload) {
                console.log(`[WEBSOCKET CHAT]: Mensagem de ${data.payload.userName || 'ID:' + data.payload.userId}.`);
                
                const broadcastMessage = JSON.stringify({
                    type: 'CHAT_MESSAGE',
                    payload: data.payload
                });

                // Reenvia para todos (Broadcast simples)
                wss.clients.forEach((client) => {
                    if (client.readyState === WebSocket.OPEN) {
                        client.send(broadcastMessage);
                    }
                });
            }
        } catch (e) {
            console.error('[WEBSOCKET MSG]: Erro ao processar JSON:', e);
        }
    });

    // --- 3. LÓGICA DE DESCONEXÃO ---
    ws.on('close', () => {
        if (ws.userId) {
            const userId = ws.userId;
            const userConnections = connectedClients.get(userId);

            if (userConnections) {
                userConnections.delete(ws); // Remove este socket específico
                
                // Se o usuário fechou todas as abas/apps, remove do mapa global
                if (userConnections.size === 0) {
                    connectedClients.delete(userId);
                    console.log(`[WEBSOCKET]: ID ${userId} ficou OFFLINE.`);
                } else {
                    console.log(`[WEBSOCKET]: ID ${userId} fechou uma conexão, mas continua Online em outra.`);
                }
            }
            
            // Avisa TODOS que a lista mudou (para pintar a bolinha vermelha/cinza)
            broadcastOnlineUsersList();
        }
    });

    ws.on('error', (error) => {
        console.error('[WEBSOCKET]: Erro na conexão:', error);
    });
});


// --- FUNÇÃO DE BROADCAST (Para Chat e outros) ---
function broadcast(message) {
    let totalConnections = 0;
    connectedClients.forEach(c => totalConnections += c.size);
    if (totalConnections === 0) return;

    for (const connections of connectedClients.values()) {
        for (const clientWs of connections) {
            if (clientWs.readyState === WebSocket.OPEN) {
                clientWs.send(message);
            }
        }
    }
}
// --- FUNÇÃO notifyClients (ESPECÍFICA PARA DASHBOARD/TELAS) ---
// Adicionada aqui para corrigir o ReferenceError
function notifyClients() {
    const message = JSON.stringify({ type: 'TELAS_UPDATE' });

    // Filtra apenas conexões ativas para enviar o update
    let count = 0;
    for (const connections of connectedClients.values()) {
        for (const clientWs of connections) {
            if (clientWs.readyState === WebSocket.OPEN) {
                clientWs.send(message);
                count++;
            }
        }
    }
    console.log(`[BROADCAST TELAS]: Notificando ${count} clientes sobre atualização.`);
}
// Função de parsing de data robusta para valores de Excel e strings
function parseExcelDate(value) {
    if (value === null || value === undefined || value === '') {
        return null;
    }

    // Tenta interpretar como número de série do Excel (tipo mais comum de erro)
    if (typeof value === 'number' && value > 0) {
        const excelDate = new Date(Date.UTC(0, 0, value - 1));
        if (moment(excelDate).isValid()) {
            return moment(excelDate).format('YYYY-MM-DD');
        }
    }

    const valueAsString = String(value).trim();

    // Tenta interpretar como string no formato DD/MM/YYYY ou YYYY-MM-DD
    const momentDate = moment(valueAsString, ['DD/MM/YYYY', 'YYYY-MM-DD'], true);
    if (momentDate.isValid()) {
        return momentDate.format('YYYY-MM-DD');
    }

    return null;
}
// Função para agendar o CRON para a verificação de planos de ação
const agendarVerificacaoDeAcoes = async () => {
    if (tarefaAgendadaPlanoAcao) {
        tarefaAgendadaPlanoAcao.stop();
        console.log('[CRON PLANO ACAO]: Tarefa agendada anterior foi parada.');
    }
    const query = `
        SELECT
            (SELECT valor FROM configuracoes WHERE chave = 'horario_plano_acao') AS horario_salvo,
            (SELECT valor FROM configuracoes WHERE chave = 'notificacao_plano_acao_ativa') AS ativo_notificacoes
    `;
    try {
        const [results] = await db.promise().query(query);
        const horarioSalvo = results.length > 0 ? results[0].horario_salvo : '00:00';
        const ativoNotificacoes = results.length > 0 ? results[0].ativo_notificacoes : 'false';

        if (ativoNotificacoes !== 'true') {
            console.log('[CRON PLANO ACAO]: Notificações desativadas. Nenhum agendamento será feito.');
            return;
        }
        const [hora, minuto] = horarioSalvo.split(':');
        const horarioParaAgendar = `${minuto} ${hora} * * *`;
        console.log(`[CRON PLANO ACAO]: Horário do CRON definido para: ${horarioParaAgendar}`);
        tarefaAgendadaPlanoAcao = cron.schedule(horarioParaAgendar, async () => {
            console.log('[CRON PLANO ACAO]: Iniciando rotina de verificação de ações...');
            await verificarAcoesENotificar();
        }, {
            timezone: "America/Sao_Paulo"
        });
        console.log(`[CRON PLANO ACAO]: Nova tarefa agendada para rodar às ${horarioSalvo} com sucesso.`);
    } catch (err) {
        console.error('[CRON PLANO ACAO]: Erro ao agendar a tarefa de verificação:', err);
    }
};
// NOVO: Função para agendar o CRON para a verificação de ausentes
const agendarVerificacaoDeAusentes = async () => {
    if (tarefaAgendadaPresenca) {
        tarefaAgendadaPresenca.stop();
        console.log('[CRON PRESENCA]: Tarefa agendada anterior foi parada.');
    }
    const query = `
        SELECT
            (SELECT valor FROM configuracoes WHERE chave = 'horario_presenca') AS horario_salvo,
            (SELECT valor FROM configuracoes WHERE chave = 'notificacao_presenca_ativa') AS ativo_notificacoes
    `;
    try {
        const [results] = await db.promise().query(query);
        // <<< LINHA CORRIGIDA: Fornece um valor padrão ('00:00') se o resultado for nulo >>>
        const horarioSalvo = results.length > 0 && results[0].horario_salvo ? results[0].horario_salvo : '00:00';
        const ativoNotificacoes = results.length > 0 ? results[0].ativo_notificacoes : 'false';

        if (ativoNotificacoes !== 'true') {
            console.log('[CRON PRESENCA]: Notificações desativadas. Nenhum agendamento será feito.');
            return;
        }
        const [hora, minuto] = horarioSalvo.split(':');
        const horarioParaAgendar = `${minuto} ${hora} * * *`;
        console.log(`[CRON PRESENCA]: Horário do CRON definido para: ${horarioParaAgendar}`);
        tarefaAgendadaPresenca = cron.schedule(horarioParaAgendar, async () => {
            console.log('[CRON PRESENCA]: Iniciando rotina de verificação de ausentes...');
            await verificarAusentesENotificar();
        }, {
            timezone: "America/Sao_Paulo"
        });
        console.log(`[CRON PRESENCA]: Nova tarefa agendada para rodar às ${horarioSalvo} com sucesso.`);
    } catch (err) {
        console.error('[CRON PRESENCA]: Erro ao agendar a tarefa de verificação:', err);
    }
};
/**
 * Envia um e-mail de LEMBRETE para o responsável da ação.
 * @param {object} acao - Detalhes da ação.
 */
async function enviarLembreteResponsavel(acao) {
    console.log('[LEMBRETE LOG]: Ação recebida para lembrete:', acao);

    const nomes = acao.quem.split(',').map(n => n.trim()).filter(n => n);
    if (nomes.length === 0) {
        console.log(`[LEMBRETE]: Ação #${acao.id} não tem responsáveis válidos.`);
        return;
    }
    const [responsaveis] = await db.promise().query(
        'SELECT email_usuario, nome_usuario FROM gerenciamento_presenca_usuarios WHERE nome_usuario IN (?)',
        [nomes]
    );
    const emails = responsaveis.map(r => r.email_usuario).filter(e => e);

    if (emails.length === 0) {
        console.log(`[LEMBRETE]: Ação #${acao.id} não tem e-mails de responsáveis válidos.`);
        return;
    }

    const dataVencimento = moment(acao.quando).format('DD/MM/YYYY');
    const mailOptions = {
        from: process.env.EMAIL_FROM || 'central.siga@grupodass.ind.br',
        to: emails.join(', '),
        subject: `Lembrete: Plano de Ação #${acao.id} vence em ${dataVencimento}`,
        html: `
            <div style="font-family: Arial, sans-serif; line-height: 1.6; background-color: #f4f4f4; padding: 20px;">
                <div style="max-width: 600px; margin: 0 auto; background-color: #ffffff; border-radius: 8px; overflow: hidden; box-shadow: 0 4px 8px rgba(0,0,0,0.1);">
                    <div style="background-color: #E32636; color: #ffffff; padding: 20px; text-align: center;">
                        <h1 style="margin: 0; font-size: 24px;">Lembrete de Vencimento - Plano de Ação</h1>
                        <p style="margin: 5px 0 0; font-size: 16px;">Sistema Integrado de Gestão Aplicada</p>
                    </div>
                    <div style="padding: 20px; color: #333333;">
                        <p>Olá, <strong>${responsaveis[0].nome_usuario}</strong>,</p>
                        <p>Este é um aviso referente a uma ação do plano que exige sua atenção:</p>
                        <div style="background-color: #f9f9f9; padding: 15px; border-left: 4px solid #E32636; margin: 20px 0;">
                            <p style="margin: 0;"><strong>O Quê Fazer:</strong> <strong>${acao.o_que}</strong></p>
                            <p style="margin: 10px 0;"><strong>Responsável:</strong> ${acao.quem}</p>
                            <p style="margin: 0;"><strong>Prazo Final:</strong> <span style="color: #E32636; font-weight: bold;">${dataVencimento}</span></p>
                        </div>
                        <p style="text-align: center; margin-top: 20px;">Por favor, verifique a situação da ação e tome as medidas necessárias.</p>
                    </div>
                    <div style="background-color: #f4f4f4; color: #999999; text-align: center; padding: 10px; font-size: 12px;">
                        <p style="margin: 0;">Esta é uma mensagem automática. Por favor, não responda.</p>
                    </div>
                </div>
            </div>
        `,
    };
    console.log('[LEMBRETE LOG]: Opções de e-mail prontas para envio:', mailOptions);
    try {
        await transporter.sendMail(mailOptions);
        console.log(`[LEMBRETE]: E-mail de lembrete enviado para a ação #${acao.id} para: ${emails.join(', ')}.`);
    } catch (error) {
        console.error(`[LEMBRETE - ERRO]: Erro ao enviar e-mail para a ação #${acao.id}:`, error);
    }
}
// Função para enviar um ALERTA para o gerente
async function enviarAlertaGerente(acao) {
    console.log('[ALERTA LOG]: Ação recebida para alerta:', acao);

    const nomes = acao.quem.split(',').map(n => n.trim()).filter(n => n);
    if (nomes.length === 0) {
        console.log(`[ALERTA]: Ação #${acao.id} não tem responsáveis para buscar e-mail.`);
        return;
    }

    const [responsaveis] = await db.promise().query(
        'SELECT email_usuario, nome_usuario, email_gerente FROM gerenciamento_presenca_usuarios WHERE nome_usuario IN (?)',
        [nomes]
    );
    const emailsResponsaveis = responsaveis.map(r => r.email_usuario).filter(e => e);
    const emailGerente = responsaveis.find(r => r.email_gerente)?.email_gerente;

    if (!emailGerente && emailsResponsaveis.length === 0) {
        console.log(`[ALERTA]: Ação #${acao.id} não tem e-mail de gerente ou responsáveis para notificar.`);
        return;
    }

    const ccList = emailsResponsaveis.filter(email => email && email !== emailGerente);

    const dataVencimento = moment(acao.quando).format('DD/MM/YYYY');
    const mailOptions = {
        from: process.env.EMAIL_FROM || 'central.siga@grupodass.ind.br',
        to: emailGerente,
        cc: ccList.join(', '),
        subject: `Atenção: Ação Atrasada - Plano de Ação #${acao.id}`,
        html: `
            <div style="font-family: Arial, sans-serif; line-height: 1.6; background-color: #f4f4f4; padding: 20px;">
                <div style="max-width: 600px; margin: 0 auto; background-color: #ffffff; border-radius: 8px; overflow: hidden; box-shadow: 0 4px 8px rgba(0,0,0,0.1);">
                    <div style="background-color: #E32636; color: #ffffff; padding: 20px; text-align: center;">
                        <h1 style="margin: 0; font-size: 24px;">Alerta de Ação Atrasada - Plano de Ação</h1>
                        <p style="margin: 5px 0 0; font-size: 16px;">Sistema Integrado de Gestão Aplicada</p>
                    </div>
                    <div style="padding: 20px; color: #333333;">
                        <p>Olá,</p>
                        <p>A seguinte ação do plano de ação atingiu o prazo final e ainda está com o status <strong>"${acao.status}"</strong>:</p>
                        <div style="background-color: #f9f9f9; padding: 15px; border-left: 4px solid #E32636; margin: 20px 0;">
                            <p style="margin: 0;"><strong>O Quê Fazer:</strong> <strong>${acao.o_que}</strong></p>
                            <p style="margin: 10px 0;"><strong>Responsável:</strong> ${acao.quem}</p>
                            <p style="margin: 0;"><strong>Prazo Final:</strong> <span style="color: #E32636; font-weight: bold;">${dataVencimento}</span></p>
                        </div>
                        <p style="text-align: center; margin-top: 20px;">Por favor, verifique a situação e tome as medidas necessárias.</p>
                    </div>
                    <div style="background-color: #f4f4f4; color: #999999; text-align: center; padding: 10px; font-size: 12px;">
                        <p style="margin: 0;">Esta é uma mensagem automática. Por favor, não responda.</p>
                    </div>
                </div>
            </div>
        `,
    };
    console.log('[ALERTA LOG]: Opções de e-mail prontas para envio:', mailOptions);
    try {
        await transporter.sendMail(mailOptions);
        console.log(`[ALERTA]: E-mail de atraso enviado para a ação #${acao.id}.`);
    } catch (error) {
        console.error(`[ALERTA - ERRO]: Erro ao enviar e-mail de atraso para a ação #${acao.id}:`, error);
    }
}
// Rotina principal que verifica e dispara as notificações de plano de ação.
async function verificarAcoesENotificar() {
    console.log('[CRON JOB]: Iniciando verificação de ações (Lembretes e Atrasos)...');

    try {
        const queryLembretes = `
            SELECT id, o_que, quem, quando
            FROM gerenciamento_planoacao_db
            WHERE status != 'Concluído' AND is_deleted = 0
            AND quando = DATE_ADD(CURDATE(), INTERVAL 3 DAY);
        `;
        console.log('[CRON JOB]: Executando query para Lembretes...');
        const [lembretes] = await db.promise().query(queryLembretes);
        console.log(`[CRON JOB]: Query para Lembretes retornou ${lembretes.length} resultado(s).`);

        if (lembretes.length > 0) {
            console.log(`[CRON JOB]: ${lembretes.length} ação(ões) encontrada(s) para lembrete.`);
            for (const acao of lembretes) {
                await enviarLembreteResponsavel(acao);
            }
        } else {
            console.log('[CRON JOB]: Nenhuma ação para enviar lembrete hoje.');
        }

        const queryAtrasadas = `
            SELECT id, o_que, quem, quando, status
            FROM gerenciamento_planoacao_db
            WHERE status != 'Concluído' AND is_deleted = 0
            AND quando <= CURDATE();
        `;
        console.log('[CRON JOB]: Executando query para Ações Atrasadas...');
        const [atrasadas] = await db.promise().query(queryAtrasadas);
        console.log(`[CRON JOB]: Query para Atrasadas retornou ${atrasadas.length} resultado(s).`);

        if (atrasadas.length > 0) {
            console.log(`[CRON JOB]: ${atrasadas.length} ação(ões) encontrada(s) para alerta de atraso.`);
            for (const acao of atrasadas) {
                await enviarAlertaGerente(acao);
            }
        } else {
            console.log('[CRON JOB]: Nenhuma ação atrasada para notificar o gerente hoje.');
        }

    } catch (err) {
        console.error('[CRON JOB]: Erro ao executar a verificação de notificações:', err);
    }
}
// NOVO: Lógica que era da rota `enviar_emails_falta` foi movida para esta função
async function verificarAusentesENotificar() {
    console.log('[CRON PRESENCA]: Executando a verificação e notificação de ausentes...');
    const dataAtual = moment().format('YYYY-MM-DD');
    const primeiroDiaDoMes = moment().startOf('month').format('YYYY-MM-DD');
    try {
        const [diasComRegistro] = await db.promise().query(
            `SELECT DISTINCT DATE(data) as dia FROM gerenciamento_iniciar_gd WHERE DATE(data) BETWEEN ? AND ?`,
            [primeiroDiaDoMes, dataAtual]
        );
        if (diasComRegistro.length === 0) {
            console.log('[CRON PRESENCA]: Nenhum registro de presença encontrado no mês atual. Nenhum email será enviado.');
            return;
        }
        const diasComRegistroList = diasComRegistro.map(row => row.dia);
        const [presencasPorDiaUsuario] = await db.promise().query(
            `SELECT u.id AS user_id, u.nome_usuario, u.email_usuario, u.email_gerente, u.setor_id, DATE(p.data) AS dia FROM gerenciamento_presenca_usuarios u JOIN gerenciamento_iniciar_gd p ON u.id = p.participante_id WHERE DATE(p.data) BETWEEN ? AND ?`,
            [primeiroDiaDoMes, dataAtual]
        );
        const faltasConsolidadas = {};
        const [todosUsuarios] = await db.promise().query(
            `SELECT id AS user_id, nome_usuario, email_usuario, email_gerente, setor_id FROM gerenciamento_presenca_usuarios`
        );
        for (const user of todosUsuarios) {
            faltasConsolidadas[user.user_id] = { ...user, total_faltas: 0 };
        }
        for (const dia of diasComRegistroList) {
            const presencasDoDia = presencasPorDiaUsuario.filter(p => moment(p.dia).isSame(dia, 'day'));
            const setoresComPresenca = new Set(presencasDoDia.map(p => p.setor_id));
            for (const user of todosUsuarios) {
                const isPresente = presencasDoDia.some(p => p.user_id === user.user_id);
                if (!isPresente) {
                    if (setoresComPresenca.has(user.setor_id)) {
                        faltasConsolidadas[user.user_id].total_faltas++;
                    } else {
                        faltasConsolidadas[user.user_id].total_faltas++;
                    }
                }
            }
        }
        const emailResults = [];
        const gerenteIndustrialEmail = await getGerenteIndustrialEmail();
        for (const userId in faltasConsolidadas) {
            const usuario = faltasConsolidadas[userId];
            const totalFaltas = usuario.total_faltas;
            if (totalFaltas < 2) continue;
            const destinatarios = [usuario.email_usuario];
            const assunto = `Alerta de Faltas - ${usuario.nome_usuario}`;

            let mensagemExtra = '';
            if (totalFaltas === 2) {
                if (usuario.email_gerente) {
                    destinatarios.push(usuario.email_gerente);
                }
                mensagemExtra = `Por favor, entre em contato com seu gestor para alinhar sua participação.`;
            } else if (totalFaltas >= 3) {
                if (usuario.email_gerente) {
                    destinatarios.push(usuario.email_gerente);
                }
                if (gerenteIndustrialEmail) {
                    destinatarios.push(gerenteIndustrialEmail);
                }
                mensagemExtra = `É fundamental que você retorne à sua rotina de participação. Este e-mail também foi encaminhado ao Gerente de seu setor e ao Gerente Industrial.`;
            }

            const textoCorpo = `
                <div style="font-family: Arial, sans-serif; line-height: 1.6; background-color: #f4f4f4; padding: 20px;">
                    <div style="max-width: 600px; margin: 0 auto; background-color: #ffffff; border-radius: 8px; overflow: hidden; box-shadow: 0 4px 8px rgba(0,0,0,0.1);">
                        <div style="background-color: #E32636; color: #ffffff; padding: 20px; text-align: center;">
                            <h1 style="margin: 0; font-size: 24px;">Alerta de Faltas - GD</h1>
                            <p style="margin: 5px 0 0; font-size: 16px;">Sistema Integrado de Gestão Aplicada</p>
                        </div>
                        <div style="padding: 20px; color: #333333;">
                            <p>Olá, <strong>${usuario.nome_usuario}</strong>,</p>
                            <p>Este é um alerta sobre o registro de suas faltas nas reuniões de Gerenciamento Diário (GD). Abaixo, você encontra um resumo da sua situação no mês atual:</p>
                            <div style="background-color: #f9f9f9; padding: 15px; border-left: 4px solid #E32636; margin: 20px 0;">
                                <p style="margin: 0;"><strong>Total de Faltas no Mês:</strong> <span style="font-size: 20px; color: #E32636; font-weight: bold;">${totalFaltas}</span></p>
                                <p style="margin: 10px 0 0;"><strong>Data da Verificação:</strong> ${moment().format('DD/MM/YYYY')}</p>
                            </div>
                            <p style="text-align: center; margin-top: 20px;">${mensagemExtra}</p>
                        </div>
                        <div style="background-color: #f4f4f4; color: #999999; text-align: center; padding: 10px; font-size: 12px;">
                            <p style="margin: 0;">Esta é uma mensagem automática. Por favor, não responda.</p>
                        </div>
                    </div>
                </div>
            `;

            const destinatariosValidos = destinatarios.filter(email => email !== null && email !== undefined && email !== '');
            if (destinatariosValidos.length > 0) {
                const result = await sendAttendanceEmail(destinatariosValidos, assunto, textoCorpo);
                emailResults.push({ participante: usuario.nome_usuario, total_faltas: totalFaltas, status: result.success ? 'Sucesso' : 'Falha', message: result.success ? 'Email enviado' : result.error });
            } else {
                emailResults.push({ participante: usuario.nome_usuario, total_faltas: totalFaltas, status: 'Falha', message: 'Nenhum destinatário válido encontrado.' });
            }
        }
        console.log('[CRON PRESENCA]: Rotina de verificação de ausentes finalizada.');
    } catch (err) {
        console.error('[CRON PRESENCA]: Erro ao processar envio de emails de falta:', err);
    }
}
// Função para buscar o email do gerente industrial na tabela de configurações
const getGerenteIndustrialEmail = async () => {
    try {
        const query = `SELECT valor FROM configuracoes WHERE chave = 'email_gerente_industrial' LIMIT 1`;
        const [results] = await db.promise().query(query);
        if (results.length > 0) {
            return results[0].valor;
        }
        return null;
    } catch (error) {
        console.error('Erro ao buscar email do Gerente Industrial:', error);
        return null;
    }
};
// Função para enviar o email
const sendAttendanceEmail = async (destinatarios, assunto, textoCorpo) => {
    // A variável 'transporter' agora é acessada do escopo global,
    // garantindo que a configuração do servidor SMTP seja feita apenas uma vez.
    try {
        const info = await transporter.sendMail({
            from: process.env.EMAIL_FROM || 'central.siga@grupodass.ind.br',
            to: destinatarios.join(', '),
            subject: assunto,
            html: textoCorpo,
        });
        console.log("Email enviado: %s", info.messageId);
        return { success: true, messageId: info.messageId };
    } catch (error) {
        console.error("Erro ao enviar email:", error);
        return { success: false, error: error.message };
    }
};
server.listen(PORT, () => {
    console.log(`\n================================================================`);
    console.log(`  SERVIDOR SIGA INICIADO - NODE v22`);
    console.log(`  URL: http://localhost:${PORT}${BASE_HREF}`);
    console.log(`  STATUS: 100% OFFLINE (CanvasKit Local)`);
    console.log(`================================================================\n`);
});

/* ---------------------------------------------------------- */
/* 9. AGENDAMENTO DE TAREFAS (CRON)                           */
/* ---------------------------------------------------------- */

let tarefaAgendadaPlanoAcao;
let tarefaAgendadaPresenca;

app.post('/api/configuracao/horario', authenticateToken, async (req, res) => {
    const { horario } = req.body;
    if (!horario) {
        return res.status(400).json({ error: 'O horário é obrigatório.' });
    }
    const query = `
        INSERT INTO configuracoes (chave, valor)
        VALUES ('horario_do_sistema', ?)
        ON DUPLICATE KEY UPDATE valor = VALUES(valor);
    `;
    try {
        await db.promise().query(query, [horario]);
        // <<< ALTERAÇÃO: Chama a função que agenda, que agora verifica o status de ativo >>>
        await agendarVerificacaoDeAcoes();
        res.status(200).json({ message: 'Horário do sistema salvo com sucesso.' });
    } catch (err) {
        console.error('Erro ao salvar o horário:', err);
        res.status(500).json({ error: 'Erro interno do servidor ao salvar o horário.' });
    }
});
app.get('/api/configuracao/horario', authenticateToken, async (req, res) => {
    try {
        const [results] = await db.promise().query(`
            SELECT
                (SELECT valor FROM configuracoes WHERE chave = 'horario_plano_acao') AS plano_acao_horario,
                (SELECT valor FROM configuracoes WHERE chave = 'horario_presenca') AS presenca_horario,
                (SELECT valor FROM configuracoes WHERE chave = 'notificacao_plano_acao_ativa') AS plano_acao_ativo,
                (SELECT valor FROM configuracoes WHERE chave = 'notificacao_presenca_ativa') AS presenca_ativo
        `);

        const data = results.length > 0 ? results[0] : {};
        res.status(200).json({
            plano_acao_horario: data.plano_acao_horario || '00:00',
            presenca_horario: data.presenca_horario || '00:00',
            plano_acao_ativo: data.plano_acao_ativo === 'true',
            presenca_ativo: data.presenca_ativo === 'true'
        });
    } catch (err) {
        console.error('Erro ao buscar as configurações de horário:', err);
        res.status(500).json({ error: 'Erro interno do servidor ao buscar as configurações.' });
    }
});
app.put('/api/configuracao/horario', authenticateToken, async (req, res) => {
    const { horario, ativado } = req.body;

    if (horario === undefined || ativado === undefined) {
        return res.status(400).json({ error: 'Os campos "horario" e "ativado" (booleano) são obrigatórios.' });
    }

    try {
        const queryHorario = `
            INSERT INTO configuracoes (chave, valor)
            VALUES ('horario_do_sistema', ?)
            ON DUPLICATE KEY UPDATE valor = VALUES(valor);
        `;
        const queryAtivado = `
            INSERT INTO configuracoes (chave, valor)
            VALUES ('notificacoes_ativas', ?)
            ON DUPLICATE KEY UPDATE valor = VALUES(valor);
        `;

        await db.promise().query(queryHorario, [horario]);
        await db.promise().query(queryAtivado, [ativado ? '1' : '0']);

        // Chama a função para agendar a tarefa, que agora verifica o status de 'ativado' internamente
        await agendarVerificacaoDeAcoes();

        const message = `Horário salvo (${horario}) e notificações ${ativado ? 'ativadas' : 'desativadas'}.`;
        res.status(200).json({ message });
    } catch (err) {
        console.error('Erro ao salvar as configurações de e-mail:', err);
        res.status(500).json({ error: 'Erro interno do servidor ao salvar as configurações.' });
    }
});
app.post('/api/configuracao/horario/plano-acao', authenticateToken, async (req, res) => {
    const { horario } = req.body;
    if (!horario) {
        return res.status(400).json({ error: 'O horário é obrigatório.' });
    }
    const query = `
        INSERT INTO configuracoes (chave, valor)
        VALUES ('horario_plano_acao', ?)
        ON DUPLICATE KEY UPDATE valor = VALUES(valor);
    `;
    try {
        await db.promise().query(query, [horario]);
        await agendarVerificacaoDeAcoes();
        res.status(200).json({ message: 'Horário do Plano de Ação salvo com sucesso.' });
    } catch (err) {
        console.error('Erro ao salvar o horário do Plano de Ação:', err);
        res.status(500).json({ error: 'Erro interno do servidor ao salvar o horário.' });
    }
});
app.put('/api/configuracao/notificacoes/plano-acao', authenticateToken, async (req, res) => {
    const { ativo } = req.body;
    if (typeof ativo !== 'boolean') {
        return res.status(400).json({ error: 'O campo "ativo" (booleano) é obrigatório.' });
    }
    const status = ativo ? 'true' : 'false';
    const query = `
        INSERT INTO configuracoes (chave, valor)
        VALUES ('notificacao_plano_acao_ativa', ?)
        ON DUPLICATE KEY UPDATE valor = VALUES(valor);
    `;
    try {
        await db.promise().query(query, [status]);
        await agendarVerificacaoDeAcoes();
        res.status(200).json({ message: `Notificações de Plano de Ação foram ${ativo ? 'ativadas' : 'desativadas'} com sucesso.` });
    } catch (err) {
        console.error('Erro ao atualizar o status das notificações:', err);
        res.status(500).json({ error: 'Erro interno do servidor ao atualizar o status.' });
    }
});
app.put('/api/configuracao/notificacoes/presenca', authenticateToken, async (req, res) => {
    const { ativo } = req.body;
    if (typeof ativo !== 'boolean') {
        return res.status(400).json({ error: 'O campo "ativo" (booleano) é obrigatório.' });
    }
    const status = ativo ? 'true' : 'false';
    const query = `
        INSERT INTO configuracoes (chave, valor)
        VALUES ('notificacao_presenca_ativa', ?)
        ON DUPLICATE KEY UPDATE valor = VALUES(valor);
    `;
    try {
        await db.promise().query(query, [status]);
        await agendarVerificacaoDeAusentes();
        res.status(200).json({ message: `Notificações de Presença foram ${ativo ? 'ativadas' : 'desativadas'} com sucesso.` });
    } catch (err) {
        console.error('Erro ao atualizar o status das notificações:', err);
        res.status(500).json({ error: 'Erro interno do servidor ao atualizar o status.' });
    }
});
app.post('/api/configuracao/horario/presenca', authenticateToken, async (req, res) => {
    const { horario } = req.body;
    if (!horario) {
        return res.status(400).json({ error: 'O horário é obrigatório.' });
    }
    const query = `
        INSERT INTO configuracoes (chave, valor)
        VALUES ('horario_presenca', ?)
        ON DUPLICATE KEY UPDATE valor = VALUES(valor);
    `;
    try {
        await db.promise().query(query, [horario]);
        await agendarVerificacaoDeAusentes();
        res.status(200).json({ message: 'Horário da Presença salvo com sucesso.' });
    } catch (err) {
        console.error('Erro ao salvar o horário da Presença:', err);
        res.status(500).json({ error: 'Erro interno do servidor ao salvar o horário.' });
    }
});
// NOVA ROTA: Rota para atualizar apenas o status de ativação das notificações.
app.put('/api/configuracao/notificacoes/status', authenticateToken, async (req, res) => {
    const { ativo } = req.body;
    if (typeof ativo !== 'boolean') {
        return res.status(400).json({ error: 'O campo "ativo" (booleano) é obrigatório.' });
    }

    const status = ativo ? '1' : '0';
    const query = `
        INSERT INTO configuracoes (chave, valor)
        VALUES ('notificacoes_ativas', ?)
        ON DUPLICATE KEY UPDATE valor = VALUES(valor);
    `;

    try {
        await db.promise().query(query, [status]);
        await agendarVerificacaoDeAcoes();
        res.status(200).json({ message: `Notificações de e-mail foram ${ativo ? 'ativadas' : 'desativadas'} com sucesso.` });
    } catch (err) {
        console.error('Erro ao atualizar o status das notificações:', err);
        res.status(500).json({ error: 'Erro interno do servidor ao atualizar o status.' });
    }
});
// Esta rota agora atua como um gatilho manual para testes.
app.get('/api/configuracao/notificacao', authenticateToken, async (req, res) => {
    try {
        const [rows] = await db.promise().query(`
            SELECT
                (SELECT value FROM app_config WHERE \`key\` = 'notificacao_plano_acao_ativa') AS plano_acao_ativa,
                (SELECT value FROM app_config WHERE \`key\` = 'notificacao_presenca_ativa') AS presenca_ativa
        `);

        const planoAcaoAtiva = rows[0].plano_acao_ativa === 'true';
        const presencaAtiva = rows[0].presenca_ativa === 'true';

        res.status(200).json({
            plano_acao_ativa: planoAcaoAtiva,
            presenca_ativa: presencaAtiva
        });
    } catch (err) {
        console.error('Erro ao buscar o status de notificação:', err);
        res.status(500).json({ error: 'Erro ao buscar o status de notificação.' });
    }
});
app.post('/api/configuracao/notificacao/plano-acao', authenticateToken, (req, res) => {
    const { ativo } = req.body;
    if (typeof ativo !== 'boolean') {
        return res.status(400).json({ error: 'O valor "ativo" deve ser um booleano.' });
    }
    const valor = ativo ? 'true' : 'false';
    const sql = `
        INSERT INTO app_config (\`key\`, \`value\`)
        VALUES ('notificacao_plano_acao_ativa', ?)
        ON DUPLICATE KEY UPDATE \`value\` = ?;
    `;
    db.query(sql, [valor, valor], (err, result) => {
        if (err) {
            console.error('Erro ao atualizar notificação de Plano de Ação:', err);
            return res.status(500).json({ error: 'Erro ao atualizar notificação de Plano de Ação.' });
        }
        res.status(200).json({ message: 'Status de notificação de Plano de Ação atualizado com sucesso.' });
    });
});
app.post('/api/configuracao/notificacao/presenca', authenticateToken, (req, res) => {
    const { ativo } = req.body;
    if (typeof ativo !== 'boolean') {
        return res.status(400).json({ error: 'O valor "ativo" deve ser um booleano.' });
    }
    const valor = ativo ? 'true' : 'false';
    const sql = `
        INSERT INTO app_config (\`key\`, \`value\`)
        VALUES ('notificacao_presenca_ativa', ?)
        ON DUPLICATE KEY UPDATE \`value\` = ?;
    `;
    db.query(sql, [valor, valor], (err, result) => {
        if (err) {
            console.error('Erro ao atualizar notificação de Presença:', err);
            return res.status(500).json({ error: 'Erro ao atualizar notificação de Presença.' });
        }
        res.status(200).json({ message: 'Status de notificação de Presença atualizado com sucesso.' });
    });
});
// A aplicação inicia a tarefa agendada no início
agendarVerificacaoDeAcoes();
agendarVerificacaoDeAusentes();
/* -------------------------------------------------------------- Rotas*/'Login'/*---------------------------------------------------------------------*/

app.post('/login', async (req, res) => {
    const { cracha, senha } = req.body;

    // O SQL busca apenas pelo crachá para permitir a comparação via bcrypt
    const query = `
         SELECT
            id, nome, email, cracha, senha, is_blocked, is_admin,
            pode_gerenciar_usuarios, pode_gerenciar_permissoes, pode_concluir_plano_acao,
            NivelSSMA, NivelTempos, NivelPlanejamento, NivelQualidade, NivelDepartamentoPessoal, NivelGerenciamentoDiario,
            NivelMelhoriaContinua, NivelRelacoesHumanas, NivelModelagem, NivelTecnologiadaInformacao, NivelManutencao, NivelTelas, 
            Planejamento, Manutenção, Modelagem, Qualidade, \`Tempos e Métodos\`, \`Departamento Pessoal\`,
            \`Gerenciamento Diário\`, \`Melhoria Contínua\`, \`Tecnologia da Informação\`,
            \`Segurança Saúde Meio Ambiente\`, \`Relações Humanas\`, Telas,
            \`Chat SIGA\`, NivelChatSIGA        
        FROM user_login
        WHERE cracha = ?`;

    try {
        const [results] = await db.promise().query(query, [cracha]);

        if (results.length === 0) {
            return res.status(401).json({ error: 'Crachá não encontrado.' });
        }

        const user = results[0];

        // Comparação segura da senha com o Hash do banco
        const match = await bcrypt.compare(senha, user.senha);

        if (!match) {
            return res.status(401).json({ error: 'Senha incorreta.' });
        }

        if (user.is_blocked) {
            return res.status(403).json({ error: 'Usuário bloqueado.' });
        }

        // Payload do token incluindo is_admin e permissões críticas
        const tokenPayload = {
            id: user.id,
            cracha: user.cracha,
            nome: user.nome,
            email: user.email,
            is_admin: Boolean(user.is_admin),
            pode_gerenciar_usuarios: Boolean(user.pode_gerenciar_usuarios),
            pode_gerenciar_permissoes: Boolean(user.pode_gerenciar_permissoes),
            pode_concluir_plano_acao: Boolean(user.pode_concluir_plano_acao),
            'Chat SIGA': Boolean(user['Chat SIGA']),
            NivelChatSIGA: user.NivelChatSIGA || '',
        };

        const token = jwt.sign(tokenPayload, JWT_SECRET, { expiresIn: '24h' });

        const permissoes = {
            'Planejamento': Boolean(user.Planejamento),
            'Manutenção': Boolean(user.Manutenção),
            'Modelagem': Boolean(user.Modelagem),
            'Qualidade': Boolean(user.Qualidade),
            'Tempos e Métodos': Boolean(user['Tempos e Métodos']),
            'Departamento Pessoal': Boolean(user['Departamento Pessoal']),
            'Gerenciamento Diário': Boolean(user['Gerenciamento Diário']),
            'Melhoria Contínua': Boolean(user['Melhoria Contínua']),
            'Tecnologia da Informação': Boolean(user['Tecnologia da Informação']),
            'Segurança Saúde Meio Ambiente': Boolean(user['Segurança Saúde Meio Ambiente']),
            'Relações Humanas': Boolean(user['Relações Humanas']),
            'Telas': Boolean(user.Telas),
            'Chat SIGA': Boolean(user['Chat SIGA']),
        };

        res.status(200).json({
            message: 'Login bem-sucedido!',
            token: token,
            id: user.id,
            cracha: user.cracha,
            nome: user.nome,
            email: user.email,
            is_admin: Boolean(user.is_admin),
            permissoes: permissoes
        });

    } catch (err) {
        console.error('Erro no login:', err);
        return res.status(500).json({ error: 'Erro interno no servidor.' });
    }
});
// Apenas a rota adicionada em server.js

app.get('/api/admin/online-users', authenticateToken, authenticateCanManageUsers, (req, res) => {
    try {
        const onlineUserIds = Array.from(connectedClients.keys());
        res.status(200).json(onlineUserIds);
    } catch (e) {
        console.error('Erro ao obter usuários online:', e);
        res.status(500).json({ error: 'Erro interno do servidor.' });
    }
});
// Rota de verificação de token, AGORA ATUALIZADA para REEMITIR um novo token
app.post('/verify-token', (req, res) => {
    const authHeader = req.headers['authorization'];
    const token = authHeader && authHeader.split(' ')[1];

    if (!token) {
        return res.status(401).json({ error: 'Token não fornecido.' });
    }

    jwt.verify(token, JWT_SECRET, (err, decoded) => {
        if (err) {
            return res.status(403).json({ error: 'Token inválido ou expirado.' });
        }

        const query = `
            SELECT 
                id, cracha, nome, email, is_blocked, is_admin,
                pode_gerenciar_usuarios, pode_gerenciar_permissoes, pode_concluir_plano_acao,
                Telas, \`Chat SIGA\`
            FROM user_login 
            WHERE id = ?`;

        db.query(query, [decoded.id], (dbErr, results) => {
            if (dbErr || results.length === 0) {
                return res.status(403).json({ error: 'Usuário não encontrado.' });
            }

            const user = results[0];

            if (user.is_blocked) {
                return res.status(403).json({ error: 'Este usuário está bloqueado.' });
            }

            const newTokenPayload = {
                id: user.id,
                cracha: user.cracha,
                nome: user.nome,
                email: user.email,
                is_admin: Boolean(user.is_admin),
                pode_gerenciar_usuarios: Boolean(user.pode_gerenciar_usuarios),
                pode_gerenciar_permissoes: Boolean(user.pode_gerenciar_permissoes),
                pode_concluir_plano_acao: Boolean(user.pode_concluir_plano_acao)
            };

            const newToken = jwt.sign(newTokenPayload, JWT_SECRET, { expiresIn: '24h' });

            res.status(200).json({
                message: 'Token atualizado.',
                token: newToken,
                user: newTokenPayload,
                permissions: {
                    'Telas': Boolean(user.Telas),
                    'Chat SIGA': Boolean(user['Chat SIGA'])
                }
            });
        });
    });
});
// Rota de Login por QR Code
app.post('/login-by-qrcode', (req, res) => {
    const { cod_cracha } = req.body;
    const query = `
        SELECT
            id, nome, email, cracha, is_admin, is_blocked,
            pode_gerenciar_usuarios, pode_gerenciar_permissoes,
            Planejamento, Manutenção, Modelagem, Qualidade, \`Tempos e Métodos\`, Telas
        FROM user_login
        WHERE cod_cracha = ?`;

    db.query(query, [cod_cracha], (err, results) => {
        if (err) return res.status(500).json({ error: 'Erro interno no servidor.' });

        if (results.length > 0) {
            const user = results[0];

            if (user.is_blocked) return res.status(403).json({ error: 'Usuário bloqueado.' });

            const tokenPayload = {
                id: user.id,
                cracha: user.cracha,
                nome: user.nome,
                email: user.email,
                is_admin: Boolean(user.is_admin)
            };

            const token = jwt.sign(tokenPayload, JWT_SECRET, { expiresIn: '24h' });

            res.status(200).json({
                message: 'Login QR Code realizado.',
                token: token,
                id: user.id,
                nome: user.nome,
                is_admin: Boolean(user.is_admin),
                permissions: {
                    'Planejamento': Boolean(user.Planejamento),
                    'Manutenção': Boolean(user.Manutenção),
                    'Telas': Boolean(user.Telas)
                }
            });
        } else {
            res.status(401).json({ error: 'QR Code inválido.' });
        }
    });
});
// Rota para buscar todos os departamentos e submódulos
app.get('/api/all-permissions', (req, res) => {
    const query = 'SELECT departamento, submodulo FROM modulos_config ORDER BY departamento, submodulo';
    db.query(query, (err, results) => {
        if (err) return res.status(500).json({ error: 'Erro ao carregar configurações.' });

        const permissionsMap = {};
        results.forEach(row => {
            if (!permissionsMap[row.departamento]) {
                permissionsMap[row.departamento] = [];
            }
            permissionsMap[row.departamento].push(row.submodulo);
        });

        const structuredPermissions = Object.keys(permissionsMap).map(key => ({
            departamento: key,
            submodulos: permissionsMap[key]
        }));

        res.status(200).json(structuredPermissions);
    });
});

// Rota para buscar permissões (AJUSTADA: inclui foto_url, remove db_name da query principal)
app.get('/api/users/:cracha/permissions', authenticateToken, (req, res, next) => {
    // Verifica se o usuário está tentando acessar seus próprios dados
    const isSelf = String(req.user.cracha) === String(req.params.cracha);

    // Permite se for o próprio usuário OU se for admin OU se tiver permissão de gestão
    if (isSelf || req.user.pode_gerenciar_permissoes || req.user.is_admin) {
        return next();
    }
    return res.status(403).json({ error: 'Acesso negado. Permissão insuficiente.' });
}, (req, res) => {
    const identifier = req.params.cracha;

    const query = `
        SELECT
            cracha, nome, email, cod_cracha, is_blocked, foto_url,
            pode_gerenciar_usuarios, pode_gerenciar_permissoes, pode_concluir_plano_acao,
            NivelSSMA, NivelTempos, NivelPlanejamento, NivelQualidade, NivelDepartamentoPessoal,
            NivelGerenciamentoDiario, NivelMelhoriaContinua, NivelRelacoesHumanas, NivelModelagem,
            NivelTecnologiadaInformacao, NivelManutencao, NivelTelas, NivelChatSIGA,
            Planejamento, Manutenção, Modelagem, Qualidade, \`Tempos e Métodos\`, \`Departamento Pessoal\`,
            \`Gerenciamento Diário\`, \`Melhoria Contínua\`, \`Tecnologia da Informação\`,
            \`Segurança Saúde Meio Ambiente\`, \`Relações Humanas\`, Telas,
            \`Chat SIGA\`
        FROM user_login
        WHERE cracha = ? OR nome = ?`;

    db.query(query, [identifier, identifier], (err, results) => {
        if (err) return res.status(500).json({ error: 'Erro interno do servidor.' });
        if (results.length === 0) return res.status(404).json({ error: 'Utilizador não encontrado.' });

        const user = results[0];
        // Conversão automática de campos 0/1 para Boolean
        const booleanFields = [
            'is_blocked', 'pode_gerenciar_usuarios', 'pode_gerenciar_permissoes', 'pode_concluir_plano_acao',
            'Planejamento', 'Manutenção', 'Modelagem', 'Qualidade', 'Tempos e Métodos',
            'Departamento Pessoal', 'Gerenciamento Diário', 'Melhoria Contínua',
            'Tecnologia da Informação', 'Segurança Saúde Meio Ambiente', 'Relações Humanas',
            'Telas', 'Chat SIGA'
        ];

        booleanFields.forEach(field => {
            if (user[field] !== undefined) user[field] = Boolean(user[field]);
        });

        res.status(200).json(user);
    });
});

// Rota para buscar usuários por nome (autocomplete)
app.get('/api/users/search', (req, res) => {
    const { name } = req.query;
    if (!name || name.length < 3) {
        return res.json([]);
    }
    const query = "SELECT cracha, nome FROM user_login WHERE nome LIKE ? LIMIT 10";
    db.query(query, [`%${name}%`], (err, results) => {
        if (err) {
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        res.json(results);
    });
});
// Rota para salvar/atualizar permissões (AJUSTADA: ignora campos indesejados, sem db_name)
app.post('/api/update-permissions', authenticateToken, authenticateCanManagePermissions, (req, res) => {
    const { cracha, permissions } = req.body;
    if (!cracha || !permissions) return res.status(400).json({ error: 'Dados inválidos.' });

    const validFields = {};
    const ignoredFields = ['id', 'cracha', 'foto_url', 'reset_token', 'reset_token_expires_at', 'senha'];

    // Lista de campos que devem ser tratados como texto puro e não como booleanos
    const textFields = ['nome', 'email', 'cod_cracha'];

    Object.keys(permissions).forEach(key => {
        if (ignoredFields.includes(key)) return;

        let dbKey = key;
        // Padronização de nomes de campos vindos do Flutter
        if (key === 'Chat' || key === 'Chat SIGA') dbKey = 'Chat SIGA';
        if (key === 'NivelChat' || key === 'NivelChatSIGA') dbKey = 'NivelChatSIGA';

        const value = permissions[key];

        // Se for um campo de Nível ou um campo de texto (nome, email, etc)
        if (dbKey.startsWith('Nivel') || textFields.includes(dbKey)) {
            if (value === null || value === undefined) {
                validFields[dbKey] = (dbKey === 'cod_cracha') ? null : '';
            } else {
                validFields[dbKey] = String(value).trim();
            }
        } else {
            // Se for permissão (bool/int), converte para 0/1
            validFields[dbKey] = (value === true || value === 1 || value === '1') ? 1 : 0;
        }
    });

    const fields = Object.keys(validFields);
    if (fields.length === 0) return res.status(400).json({ error: 'Nenhum dado válido para atualizar.' });

    const setClause = fields.map(f => `\`${f}\` = ?`).join(', ');
    const query = `UPDATE user_login SET ${setClause} WHERE cracha = ?`;

    db.query(query, [...Object.values(validFields), cracha], (err, result) => {
        if (err) {
            console.error('Erro SQL:', err.sqlMessage);
            return res.status(500).json({ error: 'Erro ao salvar no banco.', details: err.sqlMessage });
        }
        res.status(200).json({ message: 'Permissões atualizadas com sucesso!' });
    });
});
// ROTA: CADASTRAR USUÁRIO (COM HASH DE SENHA)
// ROTA: CADASTRAR NOVO USUÁRIO
app.post('/api/users/add', authenticateToken, authenticateCanManageUsers, uploadUsuarios.single('foto'), async (req, res) => {

    // 1. Captura os dados do corpo da requisição
    const { cracha, codCracha, nome, email, senha } = req.body;

    // 2. Trata o caminho da foto (se houver upload)
    const foto_url = req.file
        ? path.join('uploads', 'user_fotos', req.file.filename).replace(/\\/g, "/")
        : null;

    // 3. Validação Básica
    if (!cracha || !nome || !email || !senha) {
        // Se faltou dado, apaga a foto que acabou de subir
        if (req.file) fs.unlinkSync(req.file.path);
        return res.status(400).json({ error: 'Crachá, nome, email e senha são obrigatórios.' });
    }

    try {
        // 4. Verifica Duplicidade (Crachá ou Email) no banco
        // Usamos db.promise() para poder usar await
        const [existingUsers] = await db.promise().query(
            "SELECT cracha, email FROM user_login WHERE cracha = ? OR email = ?",
            [cracha, email]
        );

        if (existingUsers.length > 0) {
            // Se já existe, apaga a foto e retorna erro
            if (req.file) fs.unlinkSync(req.file.path);

            const user = existingUsers[0];
            if (user.cracha == cracha) {
                return res.status(409).json({ error: 'Este crachá já está cadastrado.' });
            }
            if (user.email == email) {
                return res.status(409).json({ error: 'Este e-mail já está em uso.' });
            }
        }

        // 5. CRIPTOGRAFAR A SENHA (IMPORTANTE!)
        // O número 10 é o "custo" do processamento (Salt rounds)
        const hashedPassword = await bcrypt.hash(senha, 10);

        // 6. Inserir no Banco de Dados
        const insertQuery = `
            INSERT INTO user_login 
            (cracha, cod_cracha, nome, email, senha, foto_url) 
            VALUES (?, ?, ?, ?, ?, ?)
        `;

        await db.promise().query(insertQuery, [
            cracha,
            codCracha || null,
            nome,
            email,
            hashedPassword, // Salvamos o HASH, nunca a senha pura
            foto_url
        ]);

        // 7. Sucesso
        res.status(201).json({ message: `Usuário ${nome} cadastrado com sucesso!` });

    } catch (error) {
        console.error('Erro ao cadastrar usuário:', error);
        // Em caso de erro no servidor, apaga a foto para não ocupar espaço
        if (req.file) {
            try { fs.unlinkSync(req.file.path); } catch (e) { }
        }
        res.status(500).json({ error: 'Erro interno ao salvar usuário.' });
    }
});
// NOVA ROTA PARA REMOVER UM USUÁRIO
app.delete('/api/users/:cracha', authenticateToken, authenticateCanManageUsers, (req, res) => {
    const { cracha } = req.params;

    if (!cracha) return res.status(400).json({ error: 'Crachá é obrigatório.' });

    // PASSO 1: Buscar a URL da foto (SEM db_name)
    const findQuery = 'SELECT foto_url FROM user_login WHERE cracha = ?';
    db.query(findQuery, [cracha], (findErr, findResults) => {
        if (findErr) { /* ... tratamento de erro ... */
            console.error('Erro ao buscar foto para exclusão:', findErr);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        // Não retorna 404 aqui, tenta deletar mesmo assim

        const fotoUrlToDelete = findResults.length > 0 ? findResults[0].foto_url : null;

        // PASSO 2: Deletar o usuário (SEM db_name)
        const deleteQuery = "DELETE FROM user_login WHERE cracha = ?";
        db.query(deleteQuery, [cracha], (err, result) => {
            if (err) { /* ... tratamento de erro ... */
                console.error('Erro ao remover usuário:', err);
                return res.status(500).json({ error: 'Erro ao remover usuário no banco de dados.' });
            }

            if (result.affectedRows > 0) {
                res.status(200).json({ message: 'Usuário removido com sucesso!' });
            } else {
                res.status(404).json({ error: 'Usuário não encontrado para remoção.' });
            }

            // PASSO 3: Deletar o arquivo da foto
            if (fotoUrlToDelete) {
                const photoPath = path.join(__dirname, fotoUrlToDelete);
                if (fs.existsSync(photoPath)) {
                    fs.unlink(photoPath, (unlinkErr) => { if (unlinkErr) console.error(`Erro ao deletar ${photoPath}:`, unlinkErr); else console.log(`Foto deletada: ${photoPath}`); });
                }
            }
        });
    });
});
// Rota de Solicitação de Redefinição de Senha
// --- ROTA 1: SOLICITAR O TOKEN (ESQUECI MINHA SENHA) ---
app.post('/forgot-password', (req, res) => {
    const { identifier } = req.body; // Recebe o crachá do App

    if (!identifier) {
        return res.status(400).json({ error: 'Por favor, informe o crachá.' });
    }

    // 1. Busca usuário na tabela user_login
    const queryBusca = "SELECT id, email, nome FROM user_login WHERE cracha = ?";

    db.query(queryBusca, [identifier], (err, results) => {
        if (err) {
            console.error('Erro ao buscar usuário:', err);
            return res.status(500).json({ error: 'Erro interno no banco de dados.' });
        }

        if (results.length === 0) {
            return res.status(404).json({ error: 'Crachá não encontrado.' });
        }

        const user = results[0];

        // Valida se tem e-mail
        if (!user.email || user.email.trim() === '') {
            return res.status(400).json({ error: 'Este crachá não possui e-mail cadastrado.' });
        }

        // 2. Gera Token numérico de 6 dígitos
        const token = Math.floor(100000 + Math.random() * 900000).toString();

        // 3. Salva o token na tabela user_login (Válido por 1 hora)
        const queryUpdate = "UPDATE user_login SET reset_token = ?, reset_token_expires = DATE_ADD(NOW(), INTERVAL 1 HOUR) WHERE id = ?";

        db.query(queryUpdate, [token, user.id], async (errUpdate) => {
            if (errUpdate) {
                console.error('Erro ao salvar token:', errUpdate);
                return res.status(500).json({ error: 'Erro ao gerar token de recuperação.' });
            }

            // 4. Configura o E-mail
            const mailOptions = {
                from: process.env.EMAIL_FROM || "central.siga@grupodass.ind.br",
                to: user.email,
                subject: 'SIGA - Recuperação de Senha',
                html: `
                    <div style="font-family: Arial, sans-serif; padding: 20px; border: 1px solid #eee; border-radius: 10px;">
                        <h2 style="color: #333;">Olá, ${user.nome}</h2>
                        <p>Recebemos uma solicitação para redefinir a senha do crachá <strong>${identifier}</strong>.</p>
                        <p>Seu código de verificação é:</p>
                        <div style="background-color: #f9f9f9; padding: 15px; display: inline-block; border-radius: 8px; margin: 10px 0; border: 1px dashed #ccc;">
                            <h1 style="color: #E32636; letter-spacing: 5px; margin: 0;">${token}</h1>
                        </div>
                        <p style="color: #666; font-size: 12px;">Este código é válido por 1 hora.</p>
                        <hr>
                        <p style="font-size: 11px; color: #999;">Se você não solicitou a troca de senha, ignore este e-mail.</p>
                    </div>
                `
            };

            // 5. Envia
            try {
                await transporter.sendMail(mailOptions);
                console.log(`[Recuperação] Token ${token} enviado para ${user.email}`);
                res.json({ message: 'Código enviado para o seu e-mail!' });
            } catch (emailErr) {
                console.error('[SMTP] Erro ao enviar:', emailErr);
                res.status(500).json({ error: 'Falha ao enviar e-mail. Verifique o servidor.' });
            }
        });
    });
});
// --- ROTA 2: REDEFINIR A SENHA USANDO O TOKEN ---
// ROTA: REDEFINIR SENHA (COM HASH)
app.post('/reset-password', async (req, res) => {
    const { identifier, resetKey, newPassword } = req.body;

    if (!identifier || !resetKey || !newPassword) {
        return res.status(400).json({ error: 'Preencha todos os campos.' });
    }

    try {
        // 1. Verifica token
        const [users] = await db.promise().query(
            `SELECT id FROM user_login 
             WHERE cracha = ? 
             AND reset_token = ? 
             AND reset_token_expires > NOW()`,
            [identifier, resetKey]
        );

        if (users.length === 0) {
            return res.status(400).json({ error: 'Código inválido ou expirado.' });
        }

        const userId = users[0].id;

        // 2. GERA O HASH DA NOVA SENHA
        const hashedPassword = await bcrypt.hash(newPassword, 10);

        // 3. Atualiza usando o hash
        await db.promise().query(
            'UPDATE user_login SET senha = ?, reset_token = NULL, reset_token_expires = NULL WHERE id = ?',
            [hashedPassword, userId]
        );

        res.json({ message: 'Senha alterada com sucesso!' });

    } catch (error) {
        console.error('[Erro ResetPassword]:', error);
        res.status(500).json({ error: 'Erro ao redefinir senha.' });
    }
});

// Rota para buscar todos os usuários (usada na Central de Usuários)
app.get('/api/admin/users', authenticateToken, authenticateCanManageUsers, (req, res) => {
    const query = `
        SELECT id, nome, cracha, email, pode_gerenciar_usuarios, pode_gerenciar_permissoes, is_blocked 
        FROM user_login 
        ORDER BY nome ASC
    `;
    db.query(query, (err, results) => {
        if (err) {
            console.error('Erro ao buscar todos os usuários:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        const users = results.map(user => ({
            ...user,
            pode_gerenciar_usuarios: Boolean(user.pode_gerenciar_usuarios),
            pode_gerenciar_permissoes: Boolean(user.pode_gerenciar_permissoes),
            is_blocked: Boolean(user.is_blocked)
        }));
        res.status(200).json(users);
    });
});
// Rota para Bloquear ou desbloquear um usuário
app.put('/api/admin/users/:id/block', authenticateToken, authenticateCanManageUsers, (req, res) => {
    const { id } = req.params;
    const { block } = req.body;

    if (String(req.user.id) === String(id) && block === true) {
        return res.status(403).json({ error: 'Você não pode bloquear a si mesmo.' });
    }
    if (typeof block !== 'boolean') {
        return res.status(400).json({ error: 'O corpo da requisição deve conter um campo "block" booleano.' });
    }

    const query = 'UPDATE user_login SET is_blocked = ? WHERE id = ?';
    db.query(query, [block, id], (err, result) => {
        if (err) {
            console.error('Erro ao atualizar status de bloqueio do utilizador:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        if (result.affectedRows === 0) {
            return res.status(404).json({ error: 'Utilizador não encontrado.' });
        }

        let disconnectMessage = '';
        if (block === true) {
            const userIdToDisconnect = parseInt(id, 10);
            if (connectedClients.has(userIdToDisconnect)) {
                const userConnections = connectedClients.get(userIdToDisconnect);

                userConnections.forEach(connection => {
                    connection.send(JSON.stringify({
                        type: 'force_disconnect',
                        reason: 'A sua conta foi bloqueada por um administrador.'
                    }));

                    setTimeout(() => {
                        connection.terminate();
                    }, 100);
                });

                connectedClients.delete(userIdToDisconnect);

                disconnectMessage = ' e o utilizador foi desconectado de todas as sessões ativas.';
                console.log(`[AUTH]: Utilizador ID ${userIdToDisconnect} foi bloqueado e suas conexões WebSocket foram encerradas.`);
            } else {
                console.log(`[AUTH]: Utilizador ID ${userIdToDisconnect} foi bloqueado no BD, mas não estava ligado via WebSocket.`);
            }
        }

        res.status(200).json({
            message: `Utilizador ${block ? 'bloqueado' : 'desbloqueado'} com sucesso${disconnectMessage}`
        });
    });
});
// ROTA PARA ATUALIZAR A PERMISSÃO 'pode_concluir_plano_acao'
app.put('/api/admin/users/:id/plano-acao-permission', authenticateToken, authenticateCanManagePermissions, (req, res) => {
    const { id } = req.params;
    const { canConclude } = req.body; // Esperando um booleano 'canConclude'

    if (typeof canConclude !== 'boolean') {
        return res.status(400).json({ error: 'O corpo da requisição deve conter um campo "canConclude" booleano.' });
    }

    const query = 'UPDATE user_login SET pode_concluir_plano_acao = ? WHERE id = ?';
    db.query(query, [canConclude, id], (err, result) => {
        if (err) {
            console.error('Erro ao atualizar permissão de plano de ação do usuário:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        if (result.affectedRows === 0) {
            return res.status(404).json({ error: 'Usuário não encontrado.' });
        }

        // Notifica o usuário específico sobre a mudança de permissão, se ele estiver online
        const userIdToNotify = parseInt(id, 10);
        if (connectedClients.has(userIdToNotify)) {
            // Busca os dados atualizados do usuário para enviar no payload
            db.query('SELECT * FROM user_login WHERE id = ?', [id], (err, users) => {
                if (users && users.length > 0) {
                    const updatedUser = users[0];
                    const userConnections = connectedClients.get(userIdToNotify);

                    userConnections.forEach(connection => {
                        connection.send(JSON.stringify({
                            type: 'PERMISSIONS_UPDATED',
                            payload: updatedUser
                        }));
                    });

                    console.log(`[PERMISSIONS]: Notificação de atualização enviada para o usuário ID ${userIdToNotify}.`);
                }
            });
        }

        res.status(200).json({
            message: `Permissão do usuário para concluir planos de ação foi ${canConclude ? 'concedida' : 'revogada'} com sucesso.`
        });
    });
});
// <<< ROTA NOVA para atualizar a foto de um usuário >>>
app.post('/api/users/update-photo', authenticateToken, uploadUsuarios.single('foto'), (req, res) => {
    const { cracha } = req.body;
    // const requestingUserId = req.user.id; // Descomente se precisar validar permissão

    if (!req.file) return res.status(400).json({ error: 'Nenhum arquivo de foto foi enviado.' });
    if (!cracha) {
        fs.unlinkSync(req.file.path);
        return res.status(400).json({ error: 'O crachá do usuário é obrigatório.' });
    }

    const newFotoUrl = path.join('uploads', 'user_fotos', req.file.filename).replace(/\\/g, "/");

    const findQuery = 'SELECT id, foto_url FROM user_login WHERE cracha = ?';
    db.query(findQuery, [cracha], (err, results) => {
        if (err) { /* ... tratamento de erro ... */
            console.error('Erro ao buscar usuário para atualizar foto:', err);
            fs.unlinkSync(req.file.path);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        if (results.length === 0) { /* ... usuário não encontrado ... */
            fs.unlinkSync(req.file.path);
            return res.status(404).json({ error: 'Usuário não encontrado.' });
        }

        const userToUpdate = results[0];
        const oldFotoUrl = userToUpdate.foto_url;

        // Adicione aqui validação de permissão se necessário (ex: if (userToUpdate.id !== requestingUserId && !req.user.pode_gerenciar_usuarios))

        const updateQuery = 'UPDATE user_login SET foto_url = ? WHERE cracha = ?';
        db.query(updateQuery, [newFotoUrl, cracha], (updateErr, updateResult) => {
            if (updateErr) { /* ... tratamento de erro no update ... */
                console.error('Erro ao atualizar foto no banco de dados:', updateErr);
                fs.unlinkSync(req.file.path);
                return res.status(500).json({ error: 'Erro ao salvar a nova foto no banco de dados.' });
            }

            // Deleta a foto antiga se existia
            if (oldFotoUrl) {
                const oldPhotoPath = path.join(__dirname, oldFotoUrl);
                if (fs.existsSync(oldPhotoPath)) {
                    fs.unlink(oldPhotoPath, (unlinkErr) => { if (unlinkErr) console.error('Erro ao deletar foto antiga:', unlinkErr); });
                }
            }
            res.status(200).json({ message: 'Foto atualizada com sucesso!', foto_url: newFotoUrl });
        });
    });
});
/* ---------------------------------------------------------- Rotas submodulo Resíduos - */'modal cadastrar'/*----------------------------------------------------------------*/

// Removendo aspas ` da consulta e usando o nome correto 'origem_residuo'
app.get('/api/residuos/origem', (req, res) => {
    // ✅ CORREÇÃO: Usando 'origem_residuo' sem aspas
    const query = 'SELECT DISTINCT origem_residuo FROM appssma_residuo_tp_config';
    db.query(query, (err, results) => {
        if (err) {
            console.error('Erro ao buscar origens de resíduos: ', err);
            return res.status(500).json({ error: 'Erro ao buscar origens de resíduos' });
        }
        const origensResiduos = results.map((row) => row['origem_residuo'].trim());
        res.json({ origens: origensResiduos });
    });
});

app.get('/api/residuos/setor/:origem', (req, res) => {
    let origem = req.params.origem.trim();
    // ✅ CORREÇÃO: Usando 'origem_residuo' e 'setor'
    const query = 'SELECT DISTINCT setor FROM appssma_residuo_tp_config WHERE origem_residuo = ?';
    db.query(query, [origem], (err, results) => {
        if (err) {
            console.error('Erro ao buscar setores: ', err);
            return res.status(500).json({ error: 'Erro ao buscar setores' });
        }
        const setores = results.map((row) => row['setor'].trim());
        res.json({ setores });
    });
});

app.get('/api/residuos/celulas/:origem/:setor', (req, res) => {
    let origem = req.params.origem.trim();
    let setor = req.params.setor.trim();
    // ✅ CORREÇÃO: Usando 'origem_residuo', 'setor' e 'celulas'
    const query = 'SELECT DISTINCT celulas FROM appssma_residuo_tp_config WHERE origem_residuo = ? AND setor = ?';
    db.query(query, [origem, setor], (err, results) => {
        if (err) {
            console.error('Erro ao buscar células: ', err);
            return res.status(500).json({ error: 'Erro ao buscar células' });
        }
        const celulas = results.map((row) => row.celulas.trim());
        res.json({ celulas });
    });
});

app.get('/api/residuos/turnos/:celula', (req, res) => {
    console.log('--- Requisição para /api/residuos/turnos/:celula recebida ---');
    console.log(`req.params.celula (RAW do Express): "${req.params.celula}"`);
    let celulaParam = req.params.celula.trim();
    console.log(`celulaParam (após trim): "${celulaParam}"`);
    // ✅ CORREÇÃO: Usando 'celulas' e 'turnos'
    const query = 'SELECT DISTINCT turnos FROM `appssma_residuo_tp_config` WHERE celulas = ?';
    db.query(query, [celulaParam], (err, results) => {
        if (err) {
            console.error('Erro ao buscar turnos no banco de dados: ', err);
            return res.status(500).json({ error: 'Erro interno do servidor ao buscar turnos.' });
        }
        const turnos = results.map((row) => row.turnos.trim());
        console.log('Turnos encontrados no DB para a célula:', turnos);
        res.json({ turnos });
    });
});

app.get('/api/residuos/tipos', (req, res) => {
    const query = 'SELECT DISTINCT `Tipo de Resíduo` FROM `appssma_residuo_listaresiduo_tp`';
    db.query(query, (err, results) => {
        if (err) {
            console.error('Erro ao buscar tipos de resíduos: ', err);
            return res.status(500).json({ error: 'Erro ao buscar tipos de resíduos' });
        }
        const tiposResiduos = results.map((row) => row['Tipo de Resíduo']);
        res.json({ tipos: tiposResiduos });
    });
});

// ATUALIZADO: Rota agora retorna uma lista de objetos com nome e código.
app.get('/api/residuos/:tipo', (req, res) => {
    const tipoResiduos = req.params.tipo.trim();
    // Seleciona o Nome e o Código do resíduo.
    const query = 'SELECT `Resíduo`, `Cod.` FROM `appssma_residuo_listaresiduo_tp` WHERE `Tipo de Resíduo` = ?';
    db.query(query, [tipoResiduos], (err, results) => {
        if (err) {
            console.error('Erro ao buscar resíduos: ', err);
            return res.status(500).json({ error: 'Erro ao buscar resíduos' });
        }
        // Mapeia para um array de objetos.
        const residuos = results.map((row) => ({
            nome: row['Resíduo'],
            codigo: row['Cod.']
        }));
        res.json({ residuos });
    });
});

// ✅ NOVO: Rota para buscar um resíduo pelo seu código.
app.get('/api/residuos/codigo/:codigo', (req, res) => {
    const { codigo } = req.params;
    const query = 'SELECT `Resíduo`, `Tipo de Resíduo` FROM `appssma_residuo_listaresiduo_tp` WHERE `Cod.` = ?';

    db.query(query, [codigo], (err, results) => {
        if (err) {
            console.error('Erro ao buscar resíduo por código: ', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        if (results.length > 0) {
            const residuo = {
                nome: results[0]['Resíduo'],
                tipo: results[0]['Tipo de Resíduo']
            };
            res.json({ success: true, residuo });
        } else {
            res.status(404).json({ success: false, error: 'Resíduo não encontrado.' });
        }
    });
});

app.get('/api/marcas-embalagem', (req, res) => {
    const query = 'SELECT DISTINCT `marca da embalagem` FROM `appssma_residuo_marcaembalagem_tp` WHERE `marca da embalagem` IS NOT NULL';
    db.query(query, (err, results) => {
        if (err) {
            console.error('Erro ao buscar marcas de embalagem: ', err);
            return res.status(500).json({
                success: false,
                message: 'Erro ao buscar marcas de embalagem',
                marcas: []
            });
        }
        const marcas = results.map((row) => row['marca da embalagem']).filter((marca) => marca && marca.length > 0);
        res.json({
            success: true,
            marcas: marcas || []
        });
    });
});

app.get('/api/tipos-embalagem', (req, res) => {
    const query = 'SELECT DISTINCT `tipo de embalagem` FROM `appssma_residuo_tipoembalagem_tp` WHERE `tipo de embalagem` IS NOT NULL';
    db.query(query, (err, results) => {
        if (err) {
            console.error('Erro ao buscar tipos de embalagem: ', err);
            return res.status(500).json({
                success: false,
                message: 'Erro ao buscar tipos de embalagem',
                tipos: []
            });
        }
        console.log('Resultados da consulta:', results);
        const tipos = results.map((row) => row['tipo de embalagem']).filter((tipo) => tipo && tipo.length > 0);
        console.log('Tipos filtrados:', tipos);
        res.json({
            success: true,
            tipos: tipos || []
        });
    });
});

//marcas
app.get('/api/marcas', (req, res) => {
    const query = 'SELECT DISTINCT `marcas` FROM `appssma_residuo_marcas_tp`';
    db.query(query, (err, results) => {
        if (err) {
            console.error('Erro ao buscar marcas: ', err);
            return res.status(500).json({ error: 'Erro ao buscar marcas' });
        }
        const marcas = results.map((row) => row['marcas']);
        res.json({ marcas });
    });
});

//gerente
// Rota de gerentes corrigida para buscar da tabela de config (usada no modo de EDIÇÃO)
app.get('/api/residuos/gerentes/:celula/:turno', (req, res) => {
    const celula = req.params.celula;
    const turno = req.params.turno;
    const query = 'SELECT DISTINCT `Gerentes` FROM `appssma_residuo_tp_config` WHERE `celulas` = ? AND `turnos` = ?';
    db.query(query, [celula, turno], (err, results) => {
        if (err) {
            console.error('Erro ao buscar gerentes na tabela de config: ', err);
            return res.status(500).json({ error: 'Erro ao buscar gerentes' });
        }
        if (results.length === 0) {
            return res.status(404).json({ error: 'Gerente não encontrado para esta célula e turno' });
        }
        const gerentes = results[0]['Gerentes'];
        res.json({ gerentes });
    });
});

// NOVA ROTA para buscar dados da máquina pelo patrimônio (QR Code)
app.get('/api/residuos/maquina/:patrimonio', (req, res) => {
    const { patrimonio } = req.params;
    if (!patrimonio) {
        return res.status(400).json({ error: 'O patrimônio é obrigatório.' });
    }
    const query = 'SELECT n_maq, nome_maq FROM appssma_residuo_tp_config WHERE patrimonio = ? LIMIT 1';
    db.query(query, [patrimonio], (err, results) => {
        if (err) {
            console.error('Erro ao buscar dados da máquina:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        if (results.length > 0) {
            res.status(200).json(results[0]);
        } else {
            res.status(404).json({ error: 'Máquina não encontrada para o patrimônio fornecido.' });
        }
    });
});

// ROTA DE SALVAR ATUALIZADA para incluir os dados da máquina
app.post('/api/residuos/salvar', (req, res) => {
    // ✅ LOG: Recebendo dados do formulário
    console.log('[API]: Recebendo solicitação para salvar resíduo.');
    console.log('Dados recebidos:', req.body);

    const {
        origemResiduo, setor, celula, turno, marca, tipoResiduo, residuo,
        marcaEmbalagem, tipoEmbalagem, gerentes, quantidade, peso, observacao, datahora
    } = req.body;

    const query = `
        INSERT INTO appssma_residuo_db (
            origem_residuo, setor, celula, turno, marca, tipo_residuo, residuo,
            marca_embalagem, tipo_embalagem, gerentes, quantidade, peso, observacao, datahora
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    `;

    db.query(query, [
        origemResiduo, setor, celula, turno, marca, tipoResiduo, residuo,
        marcaEmbalagem, tipoEmbalagem, gerentes, quantidade, peso, observacao, datahora
    ], (err, results) => {
        if (err) {
            // ✅ LOG: Em caso de erro no banco de dados
            console.error('[API ERRO]: Erro ao salvar dados no banco de dados:', err);
            return res.status(500).json({ error: 'Erro ao salvar os dados', details: err.sqlMessage });
        }

        // ✅ LOG: Em caso de sucesso
        console.log('[API SUCESSO]: Dados salvos com sucesso!');
        console.log('Resultados do DB:', results);

        return res.status(200).json({ message: 'Dados salvos com sucesso!' });
    });
});

// Rota para buscar Origens (predio) da PCPCA162
app.get('/api/pcpca162/origens', authenticateToken, (req, res) => {
    const query = "SELECT DISTINCT predio FROM PCPCA162 WHERE predio IS NOT NULL AND predio != '' ORDER BY predio";
    db.query(query, (err, results) => {
        if (err) {
            console.error('Erro ao buscar origens (predio) da PCPCA162:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        const origens = results.map(r => r.predio);
        res.status(200).json({ origens });
    });
});

// Rota para buscar Setores (processo) da PCPCA162
app.get('/api/pcpca162/setores/:origem', authenticateToken, (req, res) => {
    const { origem } = req.params;
    const query = "SELECT DISTINCT processo FROM PCPCA162 WHERE predio = ? AND processo IS NOT NULL AND processo != '' ORDER BY processo";
    db.query(query, [origem], (err, results) => {
        if (err) {
            console.error('Erro ao buscar setores (processo) da PCPCA162:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        const setores = results.map(r => r.processo);
        res.status(200).json({ setores });
    });
});

// Rota para buscar Celulas (nome_celula) da PCPCA162
app.get('/api/pcpca162/celulas/:origem/:setor', authenticateToken, (req, res) => {
    const { origem, setor } = req.params;
    const query = "SELECT DISTINCT nome_celula FROM PCPCA162 WHERE predio = ? AND processo = ? AND nome_celula IS NOT NULL AND nome_celula != '' ORDER BY nome_celula";
    db.query(query, [origem, setor], (err, results) => {
        if (err) {
            console.error('Erro ao buscar celulas (nome_celula) da PCPCA162:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        const celulas = results.map(r => r.nome_celula);
        res.status(200).json({ celulas });
    });
});

// Rota para buscar Turnos (nome_turno) da PCPCA162
app.get('/api/pcpca162/turnos/:celula', authenticateToken, (req, res) => {
    const { celula } = req.params;
    // <<< ALTERAÇÃO: Agora seleciona e ordena pela coluna 'nome_turno' >>>
    const query = "SELECT DISTINCT nome_turno FROM PCPCA162 WHERE nome_celula = ? AND nome_turno IS NOT NULL AND nome_turno != '' ORDER BY nome_turno";
    db.query(query, [celula], (err, results) => {
        if (err) {
            console.error('Erro ao buscar turnos (nome_turno) da PCPCA162:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        // <<< ALTERAÇÃO: Mapeia o resultado para a coluna correta 'nome_turno' >>>
        const turnos = results.map(r => r.nome_turno);
        res.status(200).json({ turnos });
    });
});

// Rota definitiva para buscar Gerente (nome_gerente_celula) da PCPCA162
// Rota para buscar Turnos (nome_turno) da PCPCA162
app.get('/api/pcpca162/turnos/:celula', authenticateToken, (req, res) => {
    const { celula } = req.params;
    // <<< ALTERAÇÃO: Agora seleciona e ordena pela coluna 'nome_turno' >>>
    const query = "SELECT DISTINCT nome_turno FROM PCPCA162 WHERE nome_celula = ? AND nome_turno IS NOT NULL AND nome_turno != '' ORDER BY nome_turno";
    db.query(query, [celula], (err, results) => {
        if (err) {
            console.error('Erro ao buscar turnos (nome_turno) da PCPCA162:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        // <<< ALTERAÇÃO: Mapeia o resultado para a coluna correta 'nome_turno' >>>
        const turnos = results.map(r => r.nome_turno);
        res.status(200).json({ turnos });
    });
});

// Rota para buscar Gerente (nome_gerente_celula) da PCPCA162
app.get('/api/pcpca162/gerentes/:celula/:turno', authenticateToken, (req, res) => {
    const { celula, turno } = req.params;
    // <<< ALTERAÇÃO: Filtra por 'nome_turno' e seleciona 'nome_gerente_celula' >>>
    const query = "SELECT DISTINCT nome_gerente_celula FROM PCPCA162 WHERE nome_celula = ? AND nome_turno = ?";
    db.query(query, [celula, turno], (err, results) => {
        if (err) {
            console.error('Erro ao buscar gerente (nome) da PCPCA162:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        if (results.length === 0) {
            return res.status(404).json({ error: 'Gerente não encontrado' });
        }
        // <<< ALTERAÇÃO: Pega o resultado da coluna 'nome_gerente_celula' >>>
        const gerente = results[0]['nome_gerente_celula'];
        res.json({ gerentes: gerente }); // Mantém a chave 'gerentes' para compatibilidade com o frontend
    });
});

/* ---------------------------------------------------------Rotas submodulo Resíduos - */'modal Dasboard'/*  ---------------------------------------------------------------*/

// NOVO: Rota para buscar os dados do dashboard de resíduos
app.get('/api/dashboard/residuos', (req, res) => {
    const { year, month, gerente, turno, setor } = req.query;

    if (!year || !month) {
        return res.status(400).json({ error: 'Ano e mês são obrigatórios.' });
    }

    let query = `
        SELECT
            celula,
            SUM(peso) as total_peso,
            COUNT(*) as total_registros
        FROM
            appssma_residuo_db
        WHERE
            YEAR(datahora) = ? AND MONTH(datahora) = ?
    `;
    const params = [year, month];

    if (gerente && gerente !== 'Todos') {
        query += ' AND gerentes = ?';
        params.push(gerente);
    }
    if (turno && turno !== 'Todos') {
        query += ' AND turno = ?';
        params.push(turno);
    }
    if (setor && setor !== 'Todos') {
        query += ' AND setor = ?';
        params.push(setor);
    }

    query += ' GROUP BY celula ORDER BY celula;';

    db.query(query, params, (err, results) => {
        if (err) {
            console.error('Erro ao buscar dados do dashboard: ', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        res.json(results);
    });
});

// NOVO: Rota para buscar os filtros de Gerentes
app.get('/api/dashboard/filtros/gerentes', (req, res) => {
    const query = "SELECT DISTINCT gerentes FROM appssma_residuo_db WHERE gerentes IS NOT NULL AND gerentes != '' ORDER BY gerentes;";
    db.query(query, (err, results) => {
        if (err) {
            console.error('Erro ao buscar gerentes para filtro: ', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        const gerentes = results.map(row => row.gerentes);
        res.json(gerentes);
    });
});

// NOVO: Rota para buscar os filtros de Turnos
app.get('/api/dashboard/filtros/turnos', (req, res) => {
    const query = "SELECT DISTINCT turno FROM appssma_residuo_db WHERE turno IS NOT NULL AND turno != '' ORDER BY turno;";
    db.query(query, (err, results) => {
        if (err) {
            console.error('Erro ao buscar turnos para filtro: ', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        const turnos = results.map(row => row.turno);
        res.json(turnos);
    });
});

// NOVO: Rota para buscar dados do dashboard POR MÊS
app.get('/api/dashboard/residuos/pormes', (req, res) => {
    const { year, gerente, turno, setor } = req.query; // Adicionado 'setor'
    if (!year) {
        return res.status(400).json({ error: 'Ano é obrigatório.' });
    }
    let query = `
        SELECT
            MONTH(datahora) as mes_numero,
            SUM(peso) as total_peso,
            COUNT(*) as total_registros
        FROM
            appssma_residuo_db
        WHERE
            YEAR(datahora) = ?
    `;
    const params = [year];
    if (gerente && gerente !== 'Todos') {
        query += ' AND gerentes = ?';
        params.push(gerente);
    }
    if (turno && turno !== 'Todos') {
        query += ' AND turno = ?';
        params.push(turno);
    }
    // NOVO: Filtro de setor adicionado
    if (setor && setor !== 'Todos') {
        query += ' AND setor = ?';
        params.push(setor);
    }
    query += ' GROUP BY MONTH(datahora) ORDER BY mes_numero;';
    db.query(query, params, (err, results) => {
        if (err) {
            console.error('Erro ao buscar dados por mês: ', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        res.json(results);
    });
});

// NOVO: Rota para buscar dados do dashboard POR GERENTE
app.get('/api/dashboard/residuos/porgerente', (req, res) => {
    const { year, month, turno } = req.query;
    if (!year || !month) {
        return res.status(400).json({ error: 'Ano e mês são obrigatórios.' });
    }
    let query = `
        SELECT
            gerentes,
            SUM(peso) as total_peso,
            COUNT(*) as total_registros
        FROM
            appssma_residuo_db
        WHERE
            YEAR(datahora) = ? AND MONTH(datahora) = ? AND gerentes IS NOT NULL AND gerentes != ''
    `;
    const params = [year, month];
    if (turno && turno !== 'Todos') {
        query += ' AND turno = ?';
        params.push(turno);
    }
    query += ' GROUP BY gerentes ORDER BY total_peso DESC;';
    db.query(query, params, (err, results) => {
        if (err) {
            console.error('Erro ao buscar dados por gerente: ', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        res.json(results);
    });
});

// NOVO: Rota para buscar dados do dashboard POR NOME DO RESÍDUO
app.get('/api/dashboard/residuos/pornome', (req, res) => {
    const { year, month, gerente, turno, setor } = req.query;
    if (!year || !month) { return res.status(400).json({ error: 'Ano e mês são obrigatórios.' }); }

    let query = `
        SELECT
            tipo_residuo,
            residuo,
            SUM(peso) as total_peso,
            COUNT(*) as total_registros
        FROM appssma_residuo_db
        WHERE YEAR(datahora) = ? AND MONTH(datahora) = ? AND residuo IS NOT NULL AND residuo != '' `;
    const params = [year, month];

    if (gerente && gerente !== 'Todos') { query += ' AND gerentes = ?'; params.push(gerente); }
    if (turno && turno !== 'Todos') { query += ' AND turno = ?'; params.push(turno); }
    if (setor && setor !== 'Todos') { query += ' AND setor = ?'; params.push(setor); }

    query += ' GROUP BY tipo_residuo, residuo ORDER BY tipo_residuo, total_peso DESC;';

    db.query(query, params, (err, results) => {
        if (err) { console.error('Erro ao buscar dados por nome de resíduo: ', err); return res.status(500).json({ error: 'Erro interno do servidor.' }); }
        res.json(results);
    });
});


//NOVA ROTA PARA BUSCAR DADOS DO DASHBOARD POR SEMANA (PARA O SLIDE)
app.get('/api/dashboard/residuos/porsemana', (req, res) => {
    const { year, month, gerente, turno, setor } = req.query;

    if (!year || !month) {
        return res.status(400).json({ error: 'Ano e mês são obrigatórios.' });
    }

    let query = `
        SELECT
            celula,
            SUM(CASE WHEN (DAY(datahora) BETWEEN 1 AND 7) THEN peso ELSE 0 END) as semana_1,
            SUM(CASE WHEN (DAY(datahora) BETWEEN 8 AND 14) THEN peso ELSE 0 END) as semana_2,
            SUM(CASE WHEN (DAY(datahora) BETWEEN 15 AND 21) THEN peso ELSE 0 END) as semana_3,
            SUM(CASE WHEN (DAY(datahora) BETWEEN 22 AND 28) THEN peso ELSE 0 END) as semana_4,
            SUM(CASE WHEN (DAY(datahora) > 28) THEN peso ELSE 0 END) as semana_5,
            SUM(peso) as total_peso_mes
        FROM
            appssma_residuo_db
        WHERE
            YEAR(datahora) = ? AND MONTH(datahora) = ?
            AND celula IS NOT NULL AND celula != ''
    `;
    const params = [year, month];

    if (gerente && gerente !== 'Todos') {
        query += ' AND gerentes = ?';
        params.push(gerente);
    }
    if (turno && turno !== 'Todos') {
        query += ' AND turno = ?';
        params.push(turno);
    }
    if (setor && setor !== 'Todos') {
        query += ' AND setor = ?';
        params.push(setor);
    }

    query += ' GROUP BY celula ORDER BY total_peso_mes DESC;';

    db.query(query, params, (err, results) => {
        if (err) {
            console.error('Erro ao buscar dados do dashboard por semana: ', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        res.json(results);
    });
});

// NOVO: Rota para buscar os filtros de Setores
app.get('/api/dashboard/filtros/setores', (req, res) => {
    const query = "SELECT DISTINCT setor FROM appssma_residuo_db WHERE setor IS NOT NULL AND setor != '' ORDER BY setor ASC;";
    db.query(query, (err, results) => {
        if (err) {
            console.error('Erro ao buscar setores para filtro: ', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        const setores = results.map(row => row.setor);
        res.json(setores);
    });
});


// ROTA PARA O SLIDE ANUAL (SETORES VS MESES)
app.get('/api/dashboard/residuos/anualporsetor', (req, res) => {
    const { year, gerente, turno, setor } = req.query;

    if (!year) {
        return res.status(400).json({ error: 'O ano é obrigatório.' });
    }

    let query = `
        SELECT
            setor,
            SUM(CASE WHEN MONTH(datahora) = 1 THEN peso ELSE 0 END) as jan,
            SUM(CASE WHEN MONTH(datahora) = 2 THEN peso ELSE 0 END) as fev,
            SUM(CASE WHEN MONTH(datahora) = 3 THEN peso ELSE 0 END) as mar,
            SUM(CASE WHEN MONTH(datahora) = 4 THEN peso ELSE 0 END) as abr,
            SUM(CASE WHEN MONTH(datahora) = 5 THEN peso ELSE 0 END) as mai,
            SUM(CASE WHEN MONTH(datahora) = 6 THEN peso ELSE 0 END) as jun,
            SUM(CASE WHEN MONTH(datahora) = 7 THEN peso ELSE 0 END) as jul,
            SUM(CASE WHEN MONTH(datahora) = 8 THEN peso ELSE 0 END) as ago,
            SUM(CASE WHEN MONTH(datahora) = 9 THEN peso ELSE 0 END) as 'set',
            SUM(CASE WHEN MONTH(datahora) = 10 THEN peso ELSE 0 END) as 'out',
            SUM(CASE WHEN MONTH(datahora) = 11 THEN peso ELSE 0 END) as nov,
            SUM(CASE WHEN MONTH(datahora) = 12 THEN peso ELSE 0 END) as 'dez',
            SUM(peso) as total_anual
        FROM
            appssma_residuo_db
        WHERE
            YEAR(datahora) = ?
            AND setor IS NOT NULL AND setor != ''
    `;
    const params = [year];

    if (gerente && gerente !== 'Todos') {
        query += ' AND gerentes = ?';
        params.push(gerente);
    }
    if (turno && turno !== 'Todos') {
        query += ' AND turno = ?';
        params.push(turno);
    }
    if (setor && setor !== 'Todos') {
        query += ' AND setor = ?';
        params.push(setor);
    }

    query += ' GROUP BY setor ORDER BY total_anual DESC;';

    db.query(query, params, (err, results) => {
        if (err) {
            console.error('Erro ao buscar dados anuais por setor: ', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        res.json(results);
    });
});

// Rota para buscar dados do dashboard POR ORIGEM DO RESÍDUO
app.get('/api/dashboard/residuos/pororigem', (req, res) => {
    const { year, month, gerente, turno, setor } = req.query;
    if (!year || !month) { return res.status(400).json({ error: 'Ano e mês são obrigatórios.' }); }

    let query = `
        SELECT
            origem_residuo,
            SUM(peso) as total_peso,
            COUNT(*) as total_registros
        FROM appssma_residuo_db
        WHERE YEAR(datahora) = ? AND MONTH(datahora) = ? AND origem_residuo IS NOT NULL AND origem_residuo != ''
    `;
    const params = [year, month];

    if (gerente && gerente !== 'Todos') { query += ' AND gerentes = ?'; params.push(gerente); }
    if (turno && turno !== 'Todos') { query += ' AND turno = ?'; params.push(turno); }
    if (setor && setor !== 'Todos') { query += ' AND setor = ?'; params.push(setor); }

    query += ' GROUP BY origem_residuo ORDER BY total_peso DESC;';

    db.query(query, params, (err, results) => {
        if (err) { console.error('Erro ao buscar dados por origem: ', err); return res.status(500).json({ error: 'Erro interno do servidor.' }); }
        res.json(results);
    });
});

// Rota para buscar dados do dashboard POR MARCA
app.get('/api/dashboard/residuos/pormarca', (req, res) => {
    const { year, month, gerente, turno, setor } = req.query;
    if (!year || !month) { return res.status(400).json({ error: 'Ano e mês são obrigatórios.' }); }

    let query = `
        SELECT
            marca,
            SUM(peso) as total_peso,
            COUNT(*) as total_registros
        FROM appssma_residuo_db
        WHERE YEAR(datahora) = ? AND MONTH(datahora) = ? AND marca IS NOT NULL AND marca != ''
    `;
    const params = [year, month];

    if (gerente && gerente !== 'Todos') { query += ' AND gerentes = ?'; params.push(gerente); }
    if (turno && turno !== 'Todos') { query += ' AND turno = ?'; params.push(turno); }
    if (setor && setor !== 'Todos') { query += ' AND setor = ?'; params.push(setor); }

    query += ' GROUP BY marca ORDER BY total_peso DESC;';

    db.query(query, params, (err, results) => {
        if (err) { console.error('Erro ao buscar dados por marca: ', err); return res.status(500).json({ error: 'Erro interno do servidor.' }); }
        res.json(results);
    });
});

// Rota para buscar dados do dashboard POR TURNO
app.get('/api/dashboard/residuos/porturno', (req, res) => {
    const { year, month, gerente, turno, setor } = req.query;
    if (!year || !month) { return res.status(400).json({ error: 'Ano e mês são obrigatórios.' }); }

    let query = `
        SELECT
            turno,
            SUM(peso) as total_peso,
            COUNT(*) as total_registros
        FROM appssma_residuo_db
        WHERE YEAR(datahora) = ? AND MONTH(datahora) = ? AND turno IS NOT NULL AND turno != ''
    `;
    const params = [year, month];

    if (gerente && gerente !== 'Todos') { query += ' AND gerentes = ?'; params.push(gerente); }
    if (turno && turno !== 'Todos') { query += ' AND turno = ?'; params.push(turno); }
    if (setor && setor !== 'Todos') { query += ' AND setor = ?'; params.push(setor); }

    query += ' GROUP BY turno ORDER BY total_peso DESC;';

    db.query(query, params, (err, results) => {
        if (err) { console.error('Erro ao buscar dados por turno: ', err); return res.status(500).json({ error: 'Erro interno do servidor.' }); }
        res.json(results);
    });
});

// Rota para buscar dados de 'predio', 'setor', 'celula', 'turno' e 'gerente' a partir de um código na tabela PCPCA162
app.get('/api/ssma/qrcode/pcpca162/:codigo', authenticateToken, (req, res) => {
    const { codigo } = req.params;

    if (!codigo) {
        return res.status(400).json({ error: 'O código do QR Code é obrigatório.' });
    }

    const query = `
        SELECT predio, setor, celula, turno, gerente
        FROM PCPCA162
        WHERE codigo = ?
        LIMIT 1;
    `;

    db.query(query, [codigo], (err, results) => {
        if (err) {
            console.error('Erro ao buscar dados do QR Code na tabela PCPCA162:', err);
            return res.status(500).json({ error: 'Erro ao buscar dados do QR Code.' });
        }
        if (results.length === 0) {
            return res.status(404).json({ error: 'Dados não encontrados para o código fornecido.' });
        }
        res.status(200).json(results[0]);
    });
});

app.get('/api/config/residuos/qrcodes', authenticateToken, async (req, res) => {
    const query = `
        SELECT id, codigo, origem_residuo, setor, celulas, turnos, n_maq, nome_maq, patrimonio
        FROM appssma_residuo_tp_config
        ORDER BY setor, celulas;
    `;
    try {
        const [results] = await db.promise().query(query);
        res.status(200).json(results);
    } catch (dbError) {
        console.error('Erro ao buscar configurações do QR Code:', dbError);
        res.status(500).json({ error: 'Erro interno do servidor ao buscar as configurações.', details: dbError.message });
    }
});

app.post('/api/config/residuos/qrcode', authenticateToken, async (req, res) => {
    const { id, codigo, origem_residuo, setor, celulas, turnos, n_maq, nome_maq, patrimonio } = req.body;

    if (!codigo || !origem_residuo || !setor || !celulas || !turnos || !patrimonio || codigo === '' || patrimonio === '') {
        return res.status(400).json({ error: 'Os campos obrigatórios (código, origem, setor, células, turnos e patrimonio) são necessários e não podem ser vazios.' });
    }

    const query = `
        INSERT INTO appssma_residuo_tp_config 
        (id, codigo, origem_residuo, setor, celulas, turnos, n_maq, nome_maq, patrimonio)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
        ON DUPLICATE KEY UPDATE
        codigo = VALUES(codigo),
        origem_residuo = VALUES(origem_residuo),
        setor = VALUES(setor),
        celulas = VALUES(celulas),
        turnos = VALUES(turnos),
        n_maq = VALUES(n_maq),
        nome_maq = VALUES(nome_maq),
        patrimonio = VALUES(patrimonio);
    `;

    const values = [id || null, codigo, origem_residuo, setor, celulas, turnos, n_maq || null, nome_maq || null, patrimonio];

    try {
        const [result] = await db.promise().query(query, values);
        if (result.affectedRows > 0) {
            res.status(200).json({ message: 'Configuração de QR Code salva com sucesso.', id: id ?? result.insertId });
        } else {
            res.status(500).json({ error: 'Nenhuma alteração foi realizada.' });
        }
    } catch (dbError) {
        console.error('Erro ao salvar configuração do QR Code:', dbError);
        res.status(500).json({ error: 'Erro interno do servidor ao salvar a configuração.', details: dbError.message });
    }
});
/* --------------------------------------------------------- Rotas de Resíduos - */'modal registro'/*  ---------------------------------------------------------------*/

// Busca todos os registros, ordenados por data (usando callbacks)
app.get('/api/registros', (req, res) => {
    const query = 'SELECT * FROM appssma_residuo_db ORDER BY datahora DESC';
    db.query(query, (err, results) => {
        if (err) {
            console.error('Erro ao buscar registros:', err);
            return res.status(500).json({ error: 'Erro ao buscar registros' });
        }
        res.status(200).json({ registros: results });
    });
});

// Busca os detalhes de um registro específico pelo ID (usando callbacks)
app.get('/api/registros/detalhes/:id', (req, res) => {
    const { id } = req.params;
    const query = 'SELECT * FROM appssma_residuo_db WHERE id = ?';
    db.query(query, [id], (err, results) => {
        if (err) {
            console.error(`Erro ao buscar detalhes do registro:`, err);
            return res.status(500).json({ error: 'Erro ao buscar detalhes do registro' });
        }
        if (results.length === 0) {
            return res.status(404).json({ error: 'Registro não encontrado' });
        }
        res.status(200).json({ registro: results[0] });
    });
});

// Atualiza um registro existente (usando callbacks)
app.put('/api/registros/atualizar/:id', (req, res) => {
    const { id } = req.params;
    const fields = req.body;

    // --- INÍCIO DA CORREÇÃO ---
    // Verifica se o campo 'datahora' foi enviado na requisição para formatação
    if (fields.datahora) {
        // Usa a biblioteca 'moment' (já importada no seu projeto) para converter a data
        // do formato ISO (ex: '2025-07-07T15:06:50.000Z') para o formato aceito pelo MySQL.
        const dataFormatada = moment(fields.datahora).format('YYYY-MM-DD HH:mm:ss');

        // Se a data for válida, substitui o valor no objeto a ser salvo
        if (dataFormatada !== 'Invalid date') {
            fields.datahora = dataFormatada;
        } else {
            // Se a data for inválida, é uma boa prática removê-la para não causar um erro.
            console.warn(`Aviso: datahora inválida ('${fields.datahora}') recebida para o registro ID ${id}. O campo não será atualizado.`);
            delete fields.datahora;
        }
    }
    // --- FIM DA CORREÇÃO ---

    delete fields.id; // Evita tentar atualizar a chave primária

    const query = 'UPDATE appssma_residuo_db SET ? WHERE id = ?';
    db.query(query, [fields, id], (err, results) => {
        if (err) {
            console.error(`Erro ao atualizar o registro:`, err);
            // Retorna uma mensagem de erro mais detalhada para o cliente
            return res.status(500).json({
                error: 'Erro ao atualizar o registro',
                details: err.sqlMessage
            });
        }
        if (results.affectedRows === 0) {
            return res.status(404).json({ error: 'Registro não encontrado para atualização' });
        }
        res.status(200).json({ message: 'Registro atualizado com sucesso!' });
    });
});

// Remove um registro (usando callbacks)
app.delete('/api/registros/remover/:id', (req, res) => {
    const { id } = req.params;
    const query = 'DELETE FROM appssma_residuo_db WHERE id = ?';
    db.query(query, [id], (err, results) => {
        if (err) {
            console.error(`Erro ao remover o registro:`, err);
            return res.status(500).json({ error: 'Erro ao remover o registro' });
        }
        if (results.affectedRows === 0) {
            return res.status(404).json({ error: 'Registro não encontrado para remoção' });
        }
        res.status(200).json({ message: 'Registro removido com sucesso!' });
    });
});

/* --------------------------------------------------------- Rotas de Hidrômetro */'modal hidrômetros'/* ---------------------------------------------------------------*/

// GET: Rota para buscar a lista de hidrômetros para dropdowns (AGORA FILTRA OS ATIVOS).
app.get('/api/list_dropdowns', (req, res) => {
    // ALTERAÇÃO: Adicionado "WHERE exibir_leitura = 1"
    const query = 'SELECT id, numero_hidrometro, descricao, localizacao FROM appssma_hidrometro_tp WHERE exibir_leitura = 1 ORDER BY numero_hidrometro';
    db.query(query, (err, results) => {
        if (err) {
            console.error('Erro ao buscar hidrômetros:', err);
            return res.status(500).json({ success: false, message: 'Erro ao buscar hidrômetros' });
        }
        res.status(200).json({ success: true, hidrometros: results });
    });
});

// GET: Rota para buscar a lista completa e detalhada de hidrômetros (com os dois campos booleanos).
app.get('/api/hidrometros/list_hidrometros', (req, res) => {
    const query = 'SELECT id, numero_hidrometro, descricao, localizacao, meta, exibir_leitura, somar_consumo FROM appssma_hidrometro_tp ORDER BY numero_hidrometro';
    db.query(query, (err, results) => {
        if (err) {
            console.error('Erro ao buscar hidrômetros:', err);
            return res.status(500).json({ success: false, message: 'Erro ao buscar hidrômetros cadastrados' });
        }
        const finalResults = results.map(h => ({
            ...h,
            exibir_leitura: Boolean(h.exibir_leitura),
            somar_consumo: Boolean(h.somar_consumo)
        }));
        res.status(200).json({ success: true, hidrometros: finalResults });
    });
});

// POST: Rota para cadastrar um novo hidrômetro (com os dois campos booleanos).
app.post('/api/hidrometros/cadastrar_hidrometro', (req, res) => {
    const { numero_hidrometro, descricao, localizacao, meta, exibir_leitura, somar_consumo } = req.body;
    if (!numero_hidrometro) {
        return res.status(400).json({ success: false, message: 'Número do hidrômetro é obrigatório' });
    }

    const checkQuery = 'SELECT id FROM appssma_hidrometro_tp WHERE numero_hidrometro = ?';
    db.query(checkQuery, [numero_hidrometro], (checkErr, checkResults) => {
        if (checkErr) {
            return res.status(500).json({ success: false, message: 'Erro ao verificar hidrômetro' });
        }
        if (checkResults.length > 0) {
            return res.status(400).json({ success: false, message: 'Hidrômetro já cadastrado' });
        }

        const insertQuery = `
            INSERT INTO appssma_hidrometro_tp
                (numero_hidrometro, descricao, localizacao, meta, exibir_leitura, somar_consumo)
            VALUES (?, ?, ?, ?, ?, ?)
        `;
        db.query(insertQuery, [
            numero_hidrometro,
            descricao || null,
            localizacao || null,
            meta || null,
            exibir_leitura === true ? 1 : 0,
            somar_consumo === true ? 1 : 0
        ], (insertErr, insertResults) => {
            if (insertErr) {
                return res.status(500).json({ success: false, message: 'Erro ao cadastrar hidrômetro' });
            }
            res.status(201).json({ success: true, message: 'Hidrômetro cadastrado com sucesso!', id: insertResults.insertId });
        });
    });
});

// PUT: Rota para atualizar os detalhes de um hidrômetro (com os dois campos booleanos).
app.put('/api/hidrometros/atualiza_hidrometro/:id', (req, res) => {
    const { numero_hidrometro, descricao, localizacao, meta, exibir_leitura, somar_consumo } = req.body;
    const id = req.params.id;

    if (!numero_hidrometro) {
        return res.status(400).json({ success: false, message: 'Número do hidrômetro é obrigatório' });
    }

    const query = `
        UPDATE appssma_hidrometro_tp SET
            numero_hidrometro = ?,
            descricao = ?,
            localizacao = ?,
            meta = ?,
            exibir_leitura = ?,
            somar_consumo = ?
        WHERE id = ?
    `;
    db.query(query, [
        numero_hidrometro,
        descricao || null,
        localizacao || null,
        meta != null ? parseInt(meta) : null,
        exibir_leitura === true ? 1 : 0,
        somar_consumo === true ? 1 : 0,
        id
    ], (err, results) => {
        if (err) {
            return res.status(500).json({ success: false, message: 'Erro ao atualizar hidrômetro' });
        }
        if (results.affectedRows === 0) {
            return res.status(404).json({ success: false, message: 'Hidrômetro não encontrado' });
        }
        res.status(200).json({ success: true, message: 'Hidômetro atualizado com sucesso!' });
    });
});

// DELETE: Rota para excluir um hidrômetro.
app.delete('/api/hidrometros/exclui_hidrometro/:id', (req, res) => {
    const id = req.params.id;

    const checkQuery = 'SELECT COUNT(*) as total FROM appssma_hidrometro_db WHERE numero_hidrometro = (SELECT numero_hidrometro FROM appssma_hidrometro_tp WHERE id = ?)';

    db.query(checkQuery, [id], (checkErr, checkResults) => {
        if (checkErr) {
            console.error('Erro ao verificar leituras:', checkErr);
            return res.status(500).json({
                success: false,
                message: 'Erro ao verificar leituras associadas',
                error: checkErr.message
            });
        }

        if (checkResults[0].total > 0) {
            return res.status(400).json({
                success: false,
                message: 'Não é possível excluir - existem leituras associadas a este hidrômetro'
            });
        }

        const deleteQuery = 'DELETE FROM appssma_hidrometro_tp WHERE id = ?';

        db.query(deleteQuery, [id], (deleteErr, deleteResults) => {
            if (deleteErr) {
                console.error('Erro ao excluir hidrômetro:', deleteErr);
                return res.status(500).json({
                    success: false,
                    message: 'Erro ao excluir hidrômetro',
                    error: deleteErr.message
                });
            }

            if (deleteResults.affectedRows === 0) {
                return res.status(404).json({
                    success: false,
                    message: 'Hidrômetro não encontrado'
                });
            }

            res.status(200).json({
                success: true,
                message: 'Hidrômetro excluído com sucesso!'
            });
        });
    });
});

// POST: Rota para registrar uma nova leitura.
app.post('/api/cadastro_leitura', (req, res) => {
    const { data, numero_hidrometro, leitura } = req.body;

    if (!data || !numero_hidrometro || !leitura) {
        return res.status(400).json({
            success: false,
            message: 'Todos os campos são obrigatórios',
            required_fields: ['data', 'numero_hidrometro', 'leitura']
        });
    }

    let dataFormatada;
    try {
        const [dia, mes, ano] = data.split('/');
        dataFormatada = `${ano}-${mes.padStart(2, '0')}-${dia.padStart(2, '0')}`;

        if (isNaN(new Date(dataFormatada).getTime())) {
            throw new Error('Data inválida');
        }
    } catch (e) {
        return res.status(400).json({
            success: false,
            message: 'Formato de data inválido. Use DD/MM/YYYY',
            example: '31/12/2023'
        });
    }

    const checkHidrometroQuery = 'SELECT id FROM appssma_hidrometro_tp WHERE numero_hidrometro = ?';

    db.query(checkHidrometroQuery, [numero_hidrometro], (err, results) => {
        if (err) {
            console.error('Erro ao validar hidrômetro:', err);
            return res.status(500).json({
                success: false,
                message: 'Erro ao validar número do hidrômetro',
                error: err.message
            });
        }

        if (results.length === 0) {
            return res.status(400).json({
                success: false,
                message: 'Número do hidrômetro não cadastrado',
                suggestion: 'Verifique a lista de hidrômetros disponíveis'
            });
        }

        const leituraNum = parseInt(leitura);
        if (isNaN(leituraNum) || leituraNum < 0) {
            return res.status(400).json({
                success: false,
                message: 'Leitura deve ser um número inteiro positivo',
                received: leitura
            });
        }

        const insertQuery = `
            INSERT INTO appssma_hidrometro_db
                (data, numero_hidrometro, leitura)
            VALUES (?, ?, ?)
        `;

        db.query(insertQuery, [dataFormatada, numero_hidrometro, leituraNum], (err, results) => {
            if (err) {
                console.error('Erro ao salvar leitura:', err);
                return res.status(500).json({
                    success: false,
                    message: 'Erro ao salvar os dados no banco de dados',
                    error: err.message
                });
            }

            return res.status(201).json({
                success: true,
                message: 'Leitura registrada com sucesso!',
                id: results.insertId,
                data: dataFormatada,
                numero_hidrometro: numero_hidrometro,
                leitura: leituraNum
            });
        });
    });
});

// ROTA MODIFICADA PARA ACEITAR FILTRO DE MÊS E ANO
app.get('/api/leituras/historico_leitura', async (req, res) => {
    // Pega o ano e mês da query string (ex: /api/leituras/historico_leitura?ano=2025&mes=8)
    const { ano, mes } = req.query;

    // Constrói a cláusula WHERE dinamicamente
    let whereClause = '';
    const params = [];
    if (ano && mes) {
        whereClause = 'WHERE YEAR(h.data) = ? AND MONTH(h.data) = ?';
        params.push(ano, mes);
    }

    // Se não houver filtro, limita aos últimos 100 registros para não sobrecarregar
    const limitClause = !whereClause ? 'LIMIT 100' : '';

    const queryPrincipal = `
        SELECT
            h.id, h.data, h.numero_hidrometro, h.leitura,
            ht.descricao AS descricao_hidrometro,
            ht.localizacao AS localizacao_hidrometro,
            ht.meta AS meta_hidrometro
        FROM appssma_hidrometro_db h
        LEFT JOIN appssma_hidrometro_tp ht ON h.numero_hidrometro = ht.numero_hidrometro
        ${whereClause}
        ORDER BY h.data DESC, h.id DESC
        ${limitClause};
    `;

    db.query(queryPrincipal, params, async (err, leiturasAtuais) => {
        if (err) {
            console.error('Erro ao buscar histórico principal:', err);
            return res.status(500).json({ success: false, error: err.message });
        }

        if (leiturasAtuais.length === 0) {
            return res.json({ success: true, historico: [] });
        }

        try {
            const historicoCompletoPromises = leiturasAtuais.map(leituraAtual => {
                return new Promise((resolve, reject) => {
                    const queryAnterior = `
                        SELECT data, leitura
                        FROM appssma_hidrometro_db
                        WHERE numero_hidrometro = ? AND data < ?
                        ORDER BY data DESC
                        LIMIT 1;
                    `;

                    const dataAtualFormatada = new Date(leituraAtual.data).toISOString().split('T')[0];

                    db.query(queryAnterior, [leituraAtual.numero_hidrometro, dataAtualFormatada], (errAnterior, resAnterior) => {
                        if (errAnterior) {
                            return reject(errAnterior);
                        }

                        let leituraAnterior = null;
                        let dataAnteriorLeitura = null;
                        let consumoPeriodo = 0;

                        if (resAnterior.length > 0) {
                            leituraAnterior = parseInt(resAnterior[0].leitura) || 0;
                            dataAnteriorLeitura = new Date(resAnterior[0].data).toLocaleDateString('pt-BR');
                            consumoPeriodo = (parseInt(leituraAtual.leitura) || 0) - leituraAnterior;
                        }

                        resolve({
                            ...leituraAtual,
                            leitura: parseInt(leituraAtual.leitura) || 0,
                            data: new Date(leituraAtual.data).toLocaleDateString('pt-BR'),
                            meta_hidrometro: leituraAtual.meta_hidrometro || 0,
                            leitura_anterior: leituraAnterior,
                            data_anterior_leitura: dataAnteriorLeitura,
                            consumo_periodo: consumoPeriodo
                        });
                    });
                });
            });

            const historicoFormatado = await Promise.all(historicoCompletoPromises);
            res.json({ success: true, historico: historicoFormatado });

        } catch (e) {
            console.error('Erro ao processar leituras anteriores:', e);
            res.status(500).json({ success: false, message: 'Erro no servidor ao processar histórico.' });
        }
    });
});

// PUT: Rota para atualizar uma leitura existente.
app.put('/api/atualiza_leitura/:id', (req, res) => {
    const id = req.params.id;
    let { data, numero_hidrometro, leitura } = req.body;

    if (!data || !numero_hidrometro || !leitura) {
        return res.status(400).json({
            success: false,
            message: 'Todos os campos são obrigatórios',
            required_fields: ['data', 'numero_hidrometro', 'leitura']
        });
    }

    let dataFormatada;
    try {
        const [dia, mes, ano] = data.split('/');
        dataFormatada = `${ano}-${mes.padStart(2, '0')}-${dia.padStart(2, '0')}`;
    } catch (e) {
        return res.status(400).json({
            success: false,
            message: 'Formato de data inválido. Use DD/MM/YYYY'
        });
    }

    const leituraNum = parseInt(leitura);
    if (isNaN(leituraNum) || leituraNum < 0) {
        return res.status(400).json({
            success: false,
            message: 'Leitura deve ser um número inteiro positivo'
        });
    }

    const updateQuery = `
        UPDATE appssma_hidrometro_db SET
            data = ?,
            numero_hidrometro = ?,
            leitura = ?
        WHERE id = ?
    `;

    db.query(updateQuery, [dataFormatada, numero_hidrometro, leituraNum, id], (err, results) => {
        if (err) {
            console.error('Erro ao atualizar leitura:', err);
            return res.status(500).json({
                success: false,
                message: 'Erro ao atualizar os dados',
                error: err.message
            });
        }

        if (results.affectedRows === 0) {
            return res.status(404).json({
                success: false,
                message: 'Leitura não encontrada'
            });
        }

        return res.status(200).json({
            success: true,
            message: 'Leitura atualizada com sucesso!'
        });
    });
});

// DELETE: Rota para excluir uma leitura específica.
app.delete('/api/hidrometro/exclui_leitura/:id', (req, res) => {
    const id = req.params.id;

    const query = 'DELETE FROM appssma_hidrometro_db WHERE id = ?';

    db.query(query, [id], (err, results) => {
        if (err) {
            console.error('Erro ao excluir leitura:', err);
            return res.status(500).json({
                success: false,
                message: 'Erro ao excluir leitura',
                error: err.message
            });
        }

        if (results.affectedRows === 0) {
            return res.status(404).json({
                success: false,
                message: 'Leitura não encontrada'
            });
        }

        return res.status(200).json({
            success: true,
            message: 'Leitura excluída com sucesso!'
        });
    });
});

/* ---------------------------------------------------------------Rotas de Checklist */'aba checklist'/*---------------------------------------------------------------*/

// Rota para pegar todas as seções (distinct)
app.get('/api/sections', (req, res) => {
    db.query('SELECT DISTINCT secao FROM appssma_checklist_perguntas_tp', (err, results) => {
        if (err) {
            res.status(500).send({ message: 'Erro ao buscar seções' });
            return;
        }
        res.json(results);
    });
});

// Rota para pegar as perguntas de uma seção
app.get('/api/questions/:sectionName', (req, res) => {
    const sectionName = req.params.sectionName;
    db.query(
        'SELECT id, pergunta FROM appssma_checklist_perguntas_tp WHERE secao = ?',
        [sectionName],
        (err, results) => {
            if (err) {
                res.status(500).send({ message: 'Erro ao buscar perguntas' });
                return;
            }
            res.json(results);
        }
    );
});

// Rota para buscar o nome do usuário pelo crachá
app.get('/api/User_login/:codCracha', (req, res) => {
    const codCracha = req.params.codCracha;
    const query = 'SELECT nome FROM User_login WHERE cod_cracha = ?';
    db.query(query, [codCracha], (err, results) => {
        if (err) {
            console.error('Erro ao buscar nome pelo crachá: ', err);
            return res.status(500).json({ error: 'Erro ao buscar nome' });
        }
        if (results.length > 0) {
            res.json({ nome: results[0].nome });
        } else {
            res.status(404).json({ error: 'Crachá não encontrado' });
        }
    });
});

// Busca a coluna 'acao' em vez de 'acao_proposta'
app.get('/api/nco_action_by_question/:pergunta', (req, res) => {
    const pergunta = req.params.pergunta;
    const query = `
        SELECT acao FROM appssma_checklist_perguntas_tp
        WHERE pergunta = ? LIMIT 1
    `;
    db.query(query, [pergunta], (err, results) => {
        if (err) {
            console.error('Erro ao buscar ação proposta:', err);
            return res.status(500).send({ message: 'Erro ao buscar ação proposta.', error: err.message });
        }
        const acaoProposta = results.length > 0 ? results[0].acao : null;
        res.status(200).send({ acao_proposta: acaoProposta });
    });
});

// Rota para salvar todas as respostas do checklist
app.post('/api/save_checklist', (req, res) => {
    const responses = req.body;

    if (!Array.isArray(responses) || responses.length === 0) {
        return res.status(400).send({ message: 'Dados inválidos: esperava um array de respostas.' });
    }

    const values = [];
    let query = `
        INSERT INTO appssma_checklist_respostas (
            checklist_run_id,
            pergunta_id,
            secao,
            pergunta_texto,
            status_resposta,
            responsavel_tecnico,
            nome,
            data_inspecao,
            cracha,
            predio,
            setor,
            celula,
            turno
        ) VALUES `;
    const placeholders = [];

    responses.forEach(response => {
        if (!response.pergunta_id || !response.secao || !response.pergunta_texto || !response.status) {
            console.warn('Resposta incompleta detectada, ignorando:', response);
            return;
        }

        const runId = response.checklist_run_id || 'DEFAULT_RUN_ID';

        values.push(
            runId,
            response.pergunta_id,
            response.secao,
            response.pergunta_texto,
            response.status,
            response.responsavel_tecnico,
            response.nome,
            response.data_inspecao,
            response.cracha,
            response.predio,
            response.setor,
            response.celula,
            response.turno
        );
        placeholders.push('(?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)');
    });

    if (placeholders.length === 0) {
        return res.status(400).send({ message: 'Nenhuma resposta válida para salvar.' });
    }

    query += placeholders.join(', ');

    db.query(query, values, (err, results) => {
        if (err) {
            console.error('Erro ao salvar respostas do checklist:', err);
            return res.status(500).send({ message: 'Erro ao salvar respostas do checklist.', error: err.message });
        }
        res.status(200).send({ message: 'Checklist salvo com sucesso!', insertedRows: results.affectedRows });
    });
});

// Rota para salvar os planos de ação das não conformidades
app.post('/api/save_nco_action', (req, res) => {
    const ncoActions = req.body;

    if (!Array.isArray(ncoActions) || ncoActions.length === 0) {
        return res.status(400).send({ message: 'Dados inválidos: esperava um array de ações de NCO.' });
    }

    const values = [];
    const query = `
        INSERT INTO appssma_checklist_planoacao_db (
            checklist_run_id,
            pergunta_id,
            data_inspecao,
            n_chamado,
            acao_proposta,
            data_prazo,
            tratativa_realizada,
            observacoes
        ) VALUES ?`;

    ncoActions.forEach(action => {
        if (!action.checklist_run_id || !action.pergunta_id || !action.data_inspecao || action.tratativa_realizada === undefined) {
            console.warn('Ação de NCO incompleta detectada, ignorando:', action);
            return;
        }

        values.push([
            action.checklist_run_id,
            action.pergunta_id,
            action.data_inspecao,
            action.n_chamado || null,
            action.acao_proposta || null,
            action.data_prazo || null,
            action.tratativa_realizada,
            action.observacoes || null
        ]);
    });

    if (values.length === 0) {
        return res.status(400).send({ message: 'Nenhuma ação de NCO válida para salvar.' });
    }

    db.query(query, [values], (err, results) => {
        if (err) {
            console.error('Erro ao salvar ações de NCO:', err);
            return res.status(500).send({ message: 'Erro ao salvar ações de não conformidade.', error: err.message });
        }
        res.status(200).send({ message: 'Ações de NCO salvas com sucesso!', insertedRows: results.affectedRows });
    });
});

// Rota para buscar o texto da pergunta e a seção
app.get('/api/pergunta_texto/:perguntaId', (req, res) => {
    const { perguntaId } = req.params;
    const sql = `SELECT pergunta, secao FROM appssma_checklist_perguntas_tp WHERE id = ? LIMIT 1`;
    db.query(sql, [perguntaId], (err, results) => {
        if (err) {
            console.error('Erro ao buscar texto da pergunta:', err);
            return res.status(500).json({ message: 'Erro interno do servidor.', error: err.message });
        }
        if (results.length > 0) {
            res.status(200).json({ pergunta_texto: results[0].pergunta, secao: results[0].secao });
        } else {
            res.status(404).json({ message: 'Pergunta não encontrada.' });
        }
    });
});

// Rota para buscar os detalhes da inspeção
app.get('/api/checklist_detalhes_inspecao/:checklistRunId', (req, res) => {
    const { checklistRunId } = req.params;
    const sql = `SELECT DISTINCT predio, setor, celula, turno, responsavel_tecnico, nome, secao
                 FROM appssma_checklist_respostas
                 WHERE checklist_run_id = ? LIMIT 1`;
    db.query(sql, [checklistRunId], (err, results) => {
        if (err) {
            console.error('Erro ao buscar detalhes da inspeção:', err);
            return res.status(500).json({ message: 'Erro interno do servidor.', error: err.message });
        }
        if (results.length > 0) {
            res.status(200).json(results[0]);
        } else {
            res.status(404).json({ message: 'Detalhes da inspeção não encontrados para o checklist_run_id fornecido.' });
        }
    });
});

// Rota para concluir um plano de ação
app.put('/api/plano_acao/concluir', (req, res) => {
    const { checklist_run_id, pergunta_id } = req.body;

    if (!checklist_run_id || !pergunta_id) {
        return res.status(400).json({ error: 'checklist_run_id e pergunta_id são obrigatórios.' });
    }

    const sql = 'UPDATE appssma_checklist_planoacao_db SET tratativa_realizada = 1 WHERE checklist_run_id = ? AND pergunta_id = ?';
    db.query(sql, [checklist_run_id, pergunta_id], (err, results) => {
        if (err) {
            console.error('Erro ao concluir plano de ação:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        if (results.affectedRows > 0) {
            res.status(200).json({ message: 'Plano de ação concluído com sucesso.' });
        } else {
            res.status(404).json({ message: 'Plano de ação não encontrado ou já concluído.' });
        }
    });
});

// Rota para buscar lista de Responsáveis Técnicos (novo)
app.get('/api/responsavel_tecnico_list', (req, res) => {
    const sql = 'SELECT DISTINCT responsavel_tecnico FROM appssma_checklist_respostas ORDER BY responsavel_tecnico';
    db.query(sql, (err, results) => {
        if (err) {
            console.error('Erro ao buscar lista de responsáveis técnicos:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        // Mapeia os resultados para um array de strings
        const responsaveis = results.map(row => row.responsavel_tecnico);
        res.status(200).json(responsaveis);
    });
});

// Rota para buscar lista de Responsáveis pela Ação (atualizado para filtrar)
app.get('/api/responsavel_acao_list', (req, res) => {
    const responsavelTecnico = req.query.responsavel_tecnico; // Obtém o parâmetro de consulta
    let sql = 'SELECT DISTINCT nome FROM appssma_checklist_respostas';
    const params = [];

    if (responsavelTecnico && responsavelTecnico !== 'Todos') {
        sql += ' WHERE responsavel_tecnico = ?';
        params.push(responsavelTecnico);
    }
    sql += ' ORDER BY nome'; // Adiciona a ordenação

    db.query(sql, params, (err, results) => {
        if (err) {
            console.error('Erro ao buscar lista de responsáveis pela ação:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        const responsaveis = results.map(row => row.nome);
        res.status(200).json(responsaveis);
    });
});

// Rota para buscar lista de Células (atualizado para filtrar por Responsável Ação)
app.get('/api/celula_list', (req, res) => {
    const responsavelAcao = req.query.responsavel_acao; // Novo parâmetro de filtro
    let sql = 'SELECT DISTINCT celula FROM appssma_checklist_respostas';
    const params = [];

    if (responsavelAcao && responsavelAcao !== 'Todos') {
        sql += ' WHERE nome = ?'; // Filtra pela coluna 'nome' que corresponde a 'responsavel_acao'
        params.push(responsavelAcao);
    }
    sql += ' ORDER BY celula';

    db.query(sql, params, (err, results) => {
        if (err) {
            console.error('Erro ao buscar lista de células:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        const celulas = results.map(row => row.celula);
        res.status(200).json(celulas);
    });
});

// Rota principal para checklist_plano_acao com filtros (corrigida para não duplicar e incluir todos os dados)
app.get('/api/checklist_plano_acao', (req, res) => {
    console.log('\n--- DEBUG DA ROTA /api/checklist_plano_acao ---');
    console.log('Query Params Recebidos:', req.query);

    const { responsavel_tecnico, responsavel_acao, celula, data_prazo, tratativa_realizada } = req.query; // NOVO: tratativa_realizada

    let sql = `
        SELECT
            pa.checklist_run_id,
            pa.pergunta_id,
            pa.n_chamado,
            pa.acao_proposta,
            pa.data_prazo,
            pa.tratativa_realizada,
            pa.observacoes,
            r.data_inspecao,
            r.responsavel_tecnico, -- Inclui responsável técnico
            r.nome AS responsavel_acao_nome, -- Inclui nome do responsável pela ação
            r.celula -- Inclui célula
        FROM
            appssma_checklist_planoacao_db pa
        JOIN
            appssma_checklist_respostas r
            ON pa.checklist_run_id = r.checklist_run_id
            AND pa.pergunta_id = r.pergunta_id
        WHERE
            1=1 -- Cláusula verdadeira para facilitar a adição de condições AND
    `;
    const params = [];

    if (responsavel_tecnico && responsavel_tecnico !== 'Todos') {
        sql += ` AND r.responsavel_tecnico = ?`;
        params.push(responsavel_tecnico);
    }
    if (responsavel_acao && responsavel_acao !== 'Todos') {
        sql += ` AND r.nome = ?`;
        params.push(responsavel_acao);
    }
    if (celula && celula !== 'Todos') {
        sql += ` AND r.celula = ?`;
        params.push(celula);
    }
    if (data_prazo) {
        sql += ` AND DATE(pa.data_prazo) = ?`;
        params.push(data_prazo);
    }
    // NOVO: Adiciona a condição para tratativa_realizada
    if (tratativa_realizada !== undefined && tratativa_realizada !== null && tratativa_realizada !== 'Todos') {
        sql += ` AND pa.tratativa_realizada = ?`;
        params.push(tratativa_realizada); // '0' para pendente, '1' para concluída
    }


    // Ordenação para consistência
    sql += ' ORDER BY pa.tratativa_realizada ASC, r.data_inspecao DESC, r.predio, r.setor, r.celula';

    console.log('SQL CONSTRUÍDA (antes de db.query):', sql);
    console.log('PARÂMETROS DA QUERY (antes de db.query):', params);

    db.query(sql, params, (err, results) => {
        if (err) {
            console.error('Erro REAL da consulta ao DB:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        console.log('RESULTADOS DO DB (antes de enviar ao Flutter/Postman):', JSON.stringify(results, null, 2));
        console.log('--- FIM DEBUG DA ROTA ---\n');
        res.status(200).json(results);
    });
});

 /*---------------------------------------------------------------Rotas de Checklist */'aba registro'/*------------------------------------------------------------------*/

// Rota para buscar todos os registros de checklist com filtros
app.get('/api/checklist_registros', (req, res) => {
    let sql = `
        SELECT
            checklist_run_id,
            pergunta_id,
            secao,
            pergunta_texto,
            status_resposta,
            responsavel_tecnico,
            nome,
            data_inspecao,
            cracha,
            predio,
            setor,
            celula,
            turno
        FROM appssma_checklist_respostas
        WHERE 1=1
    `;
    const params = [];

    if (req.query.responsavel_tecnico && req.query.responsavel_tecnico !== 'Todos') {
        sql += ` AND responsavel_tecnico = ?`;
        params.push(req.query.responsavel_tecnico);
    }
    if (req.query.responsavel_acao && req.query.responsavel_acao !== 'Todos') {
        sql += ` AND nome = ?`;
        params.push(req.query.responsavel_acao);
    }
    if (req.query.predio && req.query.predio !== 'Todos') {
        sql += ` AND predio = ?`;
        params.push(req.query.predio);
    }
    if (req.query.setor && req.query.setor !== 'Todos') {
        sql += ` AND setor = ?`;
        params.push(req.query.setor);
    }
    if (req.query.celula && req.query.celula !== 'Todos') {
        sql += ` AND celula = ?`;
        params.push(req.query.celula);
    }
    if (req.query.turno && req.query.turno !== 'Todos') {
        sql += ` AND turno = ?`;
        params.push(req.query.turno);
    }
    if (req.query.status_resposta && req.query.status_resposta !== 'Todos') {
        sql += ` AND status_resposta = ?`;
        params.push(req.query.status_resposta);
    }
    if (req.query.data_inspecao) {
        sql += ` AND DATE(data_inspecao) = ?`;
        params.push(req.query.data_inspecao);
    }

    sql += ` ORDER BY data_inspecao DESC, secao ASC, pergunta_id ASC`;

    console.log('\n--- DEBUG DA ROTA /api/checklist_registros ---');
    console.log('Query Params Recebidos:', req.query);
    console.log('SQL CONSTRUÍDA (antes de db.query):', sql);
    console.log('PARÂMETROS DA QUERY (antes de db.query):', params);

    db.query(sql, params, (err, results) => {
        if (err) {
            console.error('Erro REAL da consulta ao DB (registros):', err);
            return res.status(500).json({ message: 'Erro interno do servidor.' });
        }
        console.log('RESULTADOS DO DB (registros):', JSON.stringify(results, null, 2));
        console.log('--- FIM DEBUG DA ROTA /api/checklist_registros ---\n');
        res.status(200).json(results);
    });
});

// Rotas para listas de filtros da página de Registros (appssma_checklist_respostas)
app.get('/api/checklist_responsavel_tecnico_list_registros', (req, res) => {
    const sql = `SELECT DISTINCT responsavel_tecnico FROM appssma_checklist_respostas ORDER BY responsavel_tecnico ASC`;
    db.query(sql, (err, results) => {
        if (err) {
            console.error('Erro ao buscar responsáveis técnicos para registros:', err);
            return res.status(500).json({ message: 'Erro interno do servidor.' });
        }
        const responsaveis = results.map(row => row.responsavel_tecnico);
        res.status(200).json(responsaveis);
    });
});

app.get('/api/checklist_responsavel_acao_list_registros', (req, res) => {
    const sql = `SELECT DISTINCT nome FROM appssma_checklist_respostas ORDER BY nome ASC`;
    db.query(sql, (err, results) => {
        if (err) {
            console.error('Erro ao buscar responsáveis pela ação para registros:', err);
            return res.status(500).json({ message: 'Erro interno do servidor.' });
        }
        const responsaveis = results.map(row => row.nome);
        res.status(200).json(responsaveis);
    });
});

app.get('/api/checklist_predio_list_registros', (req, res) => {
    const sql = `SELECT DISTINCT predio FROM appssma_checklist_respostas ORDER BY predio ASC`;
    db.query(sql, (err, results) => {
        if (err) {
            console.error('Erro ao buscar prédios para registros:', err);
            return res.status(500).json({ message: 'Erro interno do servidor.' });
        }
        const predios = results.map(row => row.predio);
        res.status(200).json(predios);
    });
});

app.get('/api/checklist_setor_list_registros', (req, res) => {
    const queryParams = req.query;
    let sql = `SELECT DISTINCT setor FROM appssma_checklist_respostas WHERE 1=1`;
    const params = [];

    if (queryParams.predio && queryParams.predio !== 'Todos') {
        sql += ` AND predio = ?`;
        params.push(queryParams.predio);
    }
    sql += ` ORDER BY setor ASC`;

    db.query(sql, params, (err, results) => {
        if (err) {
            console.error('Erro ao buscar setores para registros:', err);
            return res.status(500).json({ message: 'Erro interno do servidor.' });
        }
        const setores = results.map(row => row.setor);
        res.status(200).json(setores);
    });
});

app.get('/api/checklist_celula_list_registros', (req, res) => {
    const queryParams = req.query;
    let sql = `SELECT DISTINCT celula FROM appssma_checklist_respostas WHERE 1=1`;
    const params = [];

    if (queryParams.predio && queryParams.predio !== 'Todos') {
        sql += ` AND predio = ?`;
        params.push(queryParams.predio);
    }
    if (queryParams.setor && queryParams.setor !== 'Todos') {
        sql += ` AND setor = ?`;
        params.push(queryParams.setor);
    }
    sql += ` ORDER BY celula ASC`;

    db.query(sql, params, (err, results) => {
        if (err) {
            console.error('Erro ao buscar células para registros:', err);
            return res.status(500).json({ message: 'Erro interno do servidor.' });
        }
        const celulas = results.map(row => row.celula);
        res.status(200).json(celulas);
    });
});

app.get('/api/checklist_turno_list_registros', (req, res) => {
    const queryParams = req.query;
    let sql = `SELECT DISTINCT turno FROM appssma_checklist_respostas WHERE 1=1`;
    const params = [];

    if (queryParams.celula && queryParams.celula !== 'Todos') {
        sql += ` AND celula = ?`;
        params.push(queryParams.celula);
    }
    sql += ` ORDER BY turno ASC`;

    db.query(sql, params, (err, results) => {
        if (err) {
            console.error('Erro ao buscar turnos para registros:', err);
            return res.status(500).json({ message: 'Erro interno do servidor.' });
        }
        const turnos = results.map(row => row.turno);
        res.status(200).json(turnos);
    });
});

/*---------------------------------------------------------------Rotas departamento pessoal */'modal Elaborar'/*------------------------------------------------------------------*/

// POST /api/auditoria_elaboracao/salvar
app.post('/api/auditoria_elaboracao/salvar', (req, res) => {
    // 1. Extrai os dados do corpo da requisição
    const {
        nome,
        data_auditoria,
        predio,
        setor,
        celula,
        turno,
        gerente,
        marca,
        modelo,
        lote,
        ordem_producao,
        divergente_local,
        divergente_quantidade,
        observacao,
        auditor
    } = req.body;

    // 2. Validação básica para garantir que campos essenciais não estão faltando
    if (!nome || !data_auditoria) {
        return res.status(400).json({ error: 'Os campos "nome" e "data_auditoria" são obrigatórios.' });
    }

    // 3. Converte a data do formato dd/MM/yyyy para yyyy-MM-dd (padrão do MySQL)
    const [dia, mes, ano] = data_auditoria.split('/');
    const dataSQL = `${ano}-${mes}-${dia}`;

    // 4. Monta a query SQL para inserção dos dados
    const query = `
        INSERT INTO departamento_elaboracao_db (
            nome, data_auditoria, predio, setor, celula, turno, 
            gerente, marca, modelo, lote, ordem_producao, 
            divergente_local, divergente_quantidade, observacao, auditor
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    `;

    // 5. Cria um array com os valores na ordem correta para a query
    const values = [
        nome,
        dataSQL,
        predio,
        setor,
        celula,
        turno,
        gerente,
        marca,
        modelo,
        lote,
        ordem_producao,
        divergente_local,
        divergente_quantidade,
        observacao,
        auditor
    ];

    // 6. Executa a query no banco de dados
    db.query(query, values, (err, result) => {
        if (err) {
            console.error('Erro ao inserir auditoria no banco de dados:', err);
            return res.status(500).json({ error: 'Erro interno do servidor ao salvar auditoria.' });
        }

        // 7. Envia uma resposta de sucesso
        res.status(201).json({ message: 'Auditoria registrada com sucesso!', id: result.insertId });
    });
});
// Rota para buscar todas as auditorias
app.get('/api/auditorias', (req, res) => {
    const sql = 'SELECT * FROM departamento_elaboracao_db ORDER BY data_auditoria DESC, id DESC';
    // Mude db.all para db.query
    db.query(sql, (err, rows) => { // Remova o array vazio de parâmetros se não houver placeholders
        if (err) {
            console.error('Erro ao buscar auditorias do banco de dados:', err); // Adicione log para depuração
            res.status(500).json({ error: err.message });
            return;
        }
        res.status(200).json(rows);
    });
});

// ✅ Rota para Análise de IA - AGORA USANDO OPENAI
app.post('/api/ia_analise', async (req, res) => {
    // É CRÍTICO que sua chave de API seja carregada de variáveis de ambiente
    // NUNCA COLOQUE-A DIRETAMENTE NO CÓDIGO FONTE OU REPOSITÓRIOS PÚBLICOS!
    const OPENAI_API_KEY = process.env.OPENAI_API_KEY; // ✅ Carregando da variável de ambiente (nome alterado)
    const OPENAI_API_URL = "https://api.openai.com/v1/chat/completions"; // ✅ Endpoint da API da OpenAI (alterado)

    if (!OPENAI_API_KEY) {
        console.error('OPENAI_API_KEY não configurada nas variáveis de ambiente.');
        return res.status(500).json({ success: false, message: 'Chave de API da IA (OpenAI) não configurada no servidor.' });
    }

    const { pergunta_usuario, historico_leituras, todos_hidrometros } = req.body;

    if (!pergunta_usuario) {
        return res.status(400).json({ success: false, message: 'pergunta_usuario é obrigatória.' });
    }

    // Preparar os dados de consumo para a IA.
    // Quanto mais detalhado e bem estruturado, melhor a IA responderá.
    let dados_para_ia = "Dados de histórico de leituras:\n";
    if (historico_leituras && historico_leituras.length > 0) {
        historico_leituras.forEach(leitura => {
            dados_para_ia += ` - Hidrômetro: ${leitura.numero_hidrometro}, Data: ${leitura.data}, Leitura: ${leitura.leitura} m³, Consumo do Período: ${leitura.consumo_periodo} m³.\n`;
        });
    } else {
        dados_para_ia += "Nenhum histórico de leituras disponível.\n";
    }

    dados_para_ia += "\nDados dos hidrômetros cadastrados:\n";
    if (todos_hidrometros && todos_hidrometros.length > 0) {
        todos_hidrometros.forEach(hidrometro => {
            dados_para_ia += ` - Nº: ${hidrometro.numero_hidrometro}, Descrição: ${hidrometro.descricao || 'N/A'}, Localização: ${hidrometro.localizacao || 'N/A'}, Meta: ${hidrometro.meta || 'N/A'} m³.\n`;
        });
    } else {
        dados_para_ia += "Nenhum hidrômetro cadastrado disponível.\n";
    }

    // Mensagens para a API da OpenAI
    const messages = [
        { "role": "system", "content": "Você é um assistente de análise de consumo de água. Sua tarefa é analisar os dados de hidrômetros e leituras fornecidos e responder às perguntas do usuário de forma útil e informativa. Seja conciso e direto. Se a pergunta não for clara ou os dados forem insuficientes, peça mais informações." },
        { "role": "user", "content": `${dados_para_ia}\n\nPergunta: ${pergunta_usuario}` }
    ];

    try {
        const response = await axios.post(
            OPENAI_API_URL,
            {
                model: "gpt-3.5-turbo", // ✅ Nome do modelo da OpenAI. Você pode usar "gpt-4o", "gpt-4", etc., dependendo do seu acesso e custo.
                messages: messages,
                temperature: 0.7, // Ajuste para mais (mais criativo) ou menos (mais direto)
                stream: false
            },
            {
                headers: {
                    'Content-Type': 'application/json',
                    'Authorization': `Bearer ${OPENAI_API_KEY}` // ✅ Chave de API da OpenAI
                },
                timeout: 60000 // Aumenta o timeout para 60 segundos (pode ser necessário para respostas de IA)
            }
        );

        const ia_resposta = response.data.choices[0].message.content;
        res.json({ success: true, resposta_ia: ia_resposta });

    } catch (error) {
        console.error('Erro ao chamar a API da OpenAI:', error.response ? error.response.data : error.message);
        res.status(500).json({
            success: false,
            message: 'Erro ao obter resposta da IA (OpenAI).',
            error: error.response ? error.response.data : error.message
        });
    }
});
// PUT /api/auditoria_elaboracao/atualizar/:id
app.put('/api/auditoria_elaboracao/atualizar/:id', (req, res) => {
    const auditId = req.params.id;

    const {
        nome, data_auditoria, predio, setor, celula, turno, gerente, marca,
        modelo, lote, ordem_producao, divergente_local, divergente_quantidade,
        observacao, auditor, indice_conformidade
    } = req.body;

    if (!nome || !data_auditoria) {
        return res.status(400).json({ error: 'Os campos "nome" e "data_auditoria" são obrigatórios.' });
    }

    // LÓGICA DE DATA ROBUSTA
    let dataSQL;
    // Se a data vier no formato brasileiro (dd/MM/yyyy), converte para o formato do SQL.
    if (data_auditoria.includes('/')) {
        const [dia, mes, ano] = data_auditoria.split('/');
        dataSQL = `${ano}-${mes}-${dia}`;
    } else {
        // Se a data vier em outro formato (como o formato ISO do banco de dados), 
        // converte para um objeto Date e depois para o formato do SQL.
        dataSQL = new Date(data_auditoria).toISOString().split('T')[0];
    }

    const query = `
        UPDATE departamento_elaboracao_db SET
            nome = ?, data_auditoria = ?, predio = ?, setor = ?, celula = ?, 
            turno = ?, gerente = ?, marca = ?, modelo = ?, lote = ?, 
            ordem_producao = ?, divergente_local = ?, divergente_quantidade = ?, 
            observacao = ?, auditor = ?, indice_conformidade = ?
        WHERE id = ?
    `;

    const values = [
        nome, dataSQL, predio, setor, celula, turno, gerente, marca,
        modelo, lote, ordem_producao, divergente_local, divergente_quantidade,
        observacao, auditor, indice_conformidade,
        auditId
    ];

    db.query(query, values, (err, result) => {
        if (err) {
            console.error('Erro ao atualizar auditoria no banco de dados:', err);
            return res.status(500).json({ error: 'Erro interno do servidor ao atualizar auditoria.' });
        }
        if (result.affectedRows === 0) {
            return res.status(404).json({ error: 'Nenhuma auditoria encontrada com este ID para atualizar.' });
        }
        res.status(200).json({ message: 'Auditoria atualizada com sucesso!' });
    });
});

/*---------------------------------------------------------------Rotas departamento pessoal */'modal estatísticas'/*------------------------------------------------------------------*/

// Rota para buscar estatísticas por setor com filtro de data
app.get('/api/estatisticas/setores', (req, res) => {
    // Extrai ano e mês da query string
    const { ano, mes } = req.query;

    let baseQuery = `
        SELECT 
            setor, 
            COUNT(*) as total_auditorias, 
            SUM(CASE WHEN divergente_local = 'Conforme' THEN 1 ELSE 0 END) as local_conforme,
            SUM(CASE WHEN divergente_local = 'Não Conforme' THEN 1 ELSE 0 END) as local_nao_conforme,
            SUM(CASE WHEN divergente_quantidade = 'Conforme' THEN 1 ELSE 0 END) as quantidade_conforme,
            SUM(CASE WHEN divergente_quantidade = 'Não Conforme' THEN 1 ELSE 0 END) as quantidade_nao_conforme
        FROM 
            departamento_elaboracao_db 
        WHERE 
            setor IS NOT NULL AND setor != ''
    `;

    const params = [];

    // Adiciona o filtro de data se os parâmetros existirem
    if (ano && mes) {
        baseQuery += ` AND YEAR(data_auditoria) = ? AND MONTH(data_auditoria) = ?`;
        params.push(ano, mes);
    }

    const finalQuery = baseQuery + ` GROUP BY setor ORDER BY setor ASC;`;

    db.query(finalQuery, params, (err, results) => {
        if (err) {
            console.error('Erro ao buscar estatísticas no banco de dados:', err);
            return res.status(500).json({ error: 'Erro interno do servidor ao buscar estatísticas.' });
        }

        const finalResults = results.map(row => {
            const local_conforme = parseFloat(row.local_conforme) || 0;
            const local_nao_conforme = parseFloat(row.local_nao_conforme) || 0;
            const qtd_conforme = parseFloat(row.quantidade_conforme) || 0;
            const qtd_nao_conforme = parseFloat(row.quantidade_nao_conforme) || 0;

            const local_total_auditavel = local_conforme + local_nao_conforme;
            const qtd_total_auditavel = qtd_conforme + qtd_nao_conforme;

            let perc_local_conforme = 0;
            if (local_total_auditavel > 0) {
                perc_local_conforme = (local_conforme / local_total_auditavel) * 100;
            }

            let perc_qtd_conforme = 0;
            if (qtd_total_auditavel > 0) {
                perc_qtd_conforme = (qtd_conforme / qtd_total_auditavel) * 100;
            }

            return {
                setor: row.setor,
                total_auditorias: row.total_auditorias,
                percentual_local_conforme: perc_local_conforme,
                percentual_quantidade_conforme: perc_qtd_conforme
            };
        });

        res.status(200).json(finalResults);
    });
});

/*---------------------------------------------------------------Rotas Qualidade */'Modal Usuário'/*------------------------------------------------------------------*/

// Rota para salvar novos usuários (agora protegida)
app.post('/api/usuarios/calce_user', authenticateToken, uploadUsuarios.single('foto'), (req, res) => { // Usando uploadUsuarios
    const { cod_cracha, cracha, nome, predio, setor, celula, turno, numeracao, telefone, blacklist } = req.body;

    const foto_url = req.file ? path.join('uploads', 'user_fotos', req.file.filename).replace(/\\/g, "/") : null; // Ajustado o caminho da URL

    if (!nome || !predio || !setor || !celula || !turno || !cod_cracha) {
        return res.status(400).json({ error: 'Campos obrigatórios estão faltando.' });
    }

    const query = `
        INSERT INTO qualidade_calce_users_tp
        (cod_cracha, cracha, nome, predio, setor, celula, turno, numeracao, telefone, foto_url, blacklist)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    `;
    // Converte o valor do blacklist para 1 ou 0
    const values = [cod_cracha, cracha, nome, predio, setor, celula, turno, numeracao, telefone, foto_url, blacklist === '1' ? 1 : 0];

    db.query(query, values, (err, result) => {
        if (err) {
            console.error('Erro ao inserir usuário:', err);
            if (err.code === 'ER_DUP_ENTRY' || (err.sqlMessage && err.sqlMessage.includes('Duplicate entry'))) {
                return res.status(409).json({ error: 'Código de Crachá já existe para outro usuário.' });
            }
            return res.status(500).json({ error: 'Erro ao salvar o usuário.' });
        }
        res.status(201).json({ message: 'Usuário salvo com sucesso!', id: result.insertId });
    });
});

// Rota para buscar um usuário pelo código do crachá (agora protegida)
app.get('/api/usuarios/calce_user/:cod_cracha', authenticateToken, (req, res) => {
    const { cod_cracha } = req.params;

    if (!cod_cracha) {
        return res.status(400).json({ error: 'O código do crachá é obrigatório.' });
    }

    const query = 'SELECT * FROM qualidade_calce_users_tp WHERE cod_cracha = ? LIMIT 1';

    db.query(query, [cod_cracha], (err, results) => {
        if (err) {
            console.error('Erro ao buscar usuário por código do crachá: ', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        if (results.length > 0) {
            res.status(200).json(results[0]);
        } else {
            res.status(404).json({ error: 'Usuário não encontrado.' });
        }
    });
});

// Rota para buscar todos os usuários (agora protegida)
app.get('/api/usuarios/calce_users', authenticateToken, (req, res) => {
    const query = 'SELECT * FROM qualidade_calce_users_tp ORDER BY nome ASC';
    db.query(query, (err, results) => {
        if (err) {
            console.error('Erro ao buscar usuários de calce:', err);
            return res.status(500).json({ error: 'Erro interno do servidor' });
        }
        res.status(200).json(results);
    });
});

// Rota para atualizar um usuário (agora protegida)
app.put('/api/usuarios/calce_user/:id', authenticateToken, uploadUsuarios.single('foto'), (req, res) => { // Usando uploadUsuarios
    const { id } = req.params;
    const { cod_cracha, cracha, nome, predio, setor, celula, turno, numeracao, telefone, blacklist, foto_url_existente } = req.body;

    let foto_url = req.file ? path.join('uploads', 'user_fotos', req.file.filename).replace(/\\/g, "/") : foto_url_existente;

    // ✅ CORREÇÃO AQUI: Usando `typeof` ou verificando diretamente a variável `foto_url_existente`
    if (req.file) {
        db.query('SELECT foto_url FROM qualidade_calce_users_tp WHERE id = ?', [id], (err, results) => {
            if (!err && results.length > 0 && results[0].foto_url) {
                const oldFotoPath = path.join(__dirname, results[0].foto_url);
                if (fs.existsSync(oldFotoPath)) {
                    fs.unlink(oldFotoPath, (unlinkErr) => {
                        if (unlinkErr) console.error('Erro ao deletar foto antiga do usuário:', unlinkErr);
                    });
                }
            }
        });
    } else if (foto_url_existente === 'null' || foto_url_existente === '') { // ✅ CORRIGIDO
        foto_url = null;
        db.query('SELECT foto_url FROM qualidade_calce_users_tp WHERE id = ?', [id], (err, results) => {
            if (!err && results.length > 0 && results[0].foto_url) {
                const oldFotoPath = path.join(__dirname, results[0].foto_url);
                if (fs.existsSync(oldFotoPath)) {
                    fs.unlink(oldFotoPath, (unlinkErr) => {
                        if (unlinkErr) console.error('Erro ao deletar foto antiga do usuário:', unlinkErr);
                    });
                }
            }
        });
    }

    const query = `
        UPDATE qualidade_calce_users_tp SET
        cod_cracha = ?, cracha = ?, nome = ?, predio = ?, setor = ?, celula = ?,
        turno = ?, numeracao = ?, telefone = ?, foto_url = ?, blacklist = ?
        WHERE id = ?
    `;
    const values = [cod_cracha, cracha, nome, predio, setor, celula, turno, numeracao, telefone, foto_url, blacklist === '1' ? 1 : 0, id];

    db.query(query, values, (err, result) => {
        if (err) {
            console.error('Erro ao atualizar usuário:', err);
            if (err.code === 'ER_DUP_ENTRY' || (err.sqlMessage && err.sqlMessage.includes('Duplicate entry'))) {
                return res.status(409).json({ error: 'Código de Crachá já existe para outro usuário.' });
            }
            return res.status(500).json({ error: 'Erro interno do servidor' });
        }
        if (result.affectedRows === 0) {
            return res.status(404).json({ error: 'Usuário não encontrado' });
        }
        res.status(200).json({ message: 'Usuário atualizado com sucesso!' });
    });
});

// Rota DELETE para remover um usuário
app.delete('/api/usuarios/calce_user/:id', authenticateToken, (req, res) => {
    const { id } = req.params;

    // Primeiro, busca a URL da foto associada para deletar o arquivo físico
    db.query('SELECT foto_url FROM qualidade_calce_users_tp WHERE id = ?', [id], (err, results) => {
        if (err) {
            console.error('Erro ao buscar foto do usuário para deletar:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }

        const foto_url_to_delete = results.length > 0 ? results[0].foto_url : null;

        // Deleta o registro do banco de dados
        db.query('DELETE FROM qualidade_calce_users_tp WHERE id = ?', [id], (err, result) => {
            if (err) {
                console.error('Erro ao deletar usuário:', err);
                return res.status(500).json({ error: 'Erro interno do servidor' });
            }
            if (result.affectedRows === 0) {
                return res.status(404).json({ error: 'Usuário não encontrado' });
            }

            // Se uma foto_url existia e era um caminho válido, tenta deletar o arquivo físico
            if (foto_url_to_delete) {
                const absolutePath = path.join(__dirname, foto_url_to_delete);
                if (fs.existsSync(absolutePath)) { // Verifica se o arquivo existe antes de tentar deletar
                    fs.unlink(absolutePath, (unlinkErr) => {
                        if (unlinkErr) {
                            console.error('Erro ao deletar arquivo de foto do usuário:', unlinkErr);
                        }
                    });
                }
            }
            res.status(200).json({ message: 'Usuário deletado com sucesso!' });
        });
    });
});

// Rota GET para buscar todos os registros de calce
app.get('/api/qualidade/calce_registros', authenticateToken, (req, res) => {
    const query = `
        SELECT
            id,
            cod_cracha,
            cracha,
            nome,
            predio,
            setor,
            celula,
            turno,
            numeracao,
            telefone,
            responsavel_liberacao,
            marca,
            modelo,
            DATE_FORMAT(data_avaliacao_1, '%d/%m/%Y') AS data_avaliacao_1,
            status_1,
            responsavel_avaliacao_1,
            avaliacao_tecnica_1,
            foto_1_1,
            foto_1_2,
            foto_1_3,
            DATE_FORMAT(data_avaliacao_2, '%d/%m/%Y') AS data_avaliacao_2,
            status_2,
            responsavel_avaliacao_2,
            avaliacao_tecnica_2,
            foto_2_1,
            foto_2_2,
            foto_2_3,
            DATE_FORMAT(data_avaliacao_3, '%d/%m/%Y') AS data_avaliacao_3,
            status_3,
            responsavel_avaliacao_3,
            avaliacao_tecnica_3,
            foto_3_1,
            foto_3_2,
            foto_3_3
        FROM
            qualidade_calce_db
        ORDER BY
            id DESC;
    `;
    db.query(query, (err, results) => {
        if (err) {
            console.error('Erro ao buscar registros de calce:', err);
            return res.status(500).json({ error: 'Erro interno do servidor ao buscar registros.' });
        }
        res.status(200).json(results);
    });
});

/*---------------------------------------------------------------Rotas Qualidade */'responsável técnico'/*------------------------------------------------------------------*/

// Rota POST para criar um novo responsável técnico
app.post('/api/responsaveis', authenticateToken, uploadResponsaveis.single('foto'), (req, res) => { // Usando uploadResponsaveis
    const { cod_cracha, cracha, nome, funcao, telefone, numeracao, blacklist, turno } = req.body; // Adicionado 'turno'

    const foto_url = req.file ? path.join('uploads', 'responsaveis_fotos', req.file.filename).replace(/\\/g, "/") : null;

    if (!nome || !funcao || !cod_cracha || !turno) { // Validação de campos obrigatórios, incluindo turno
        return res.status(400).json({ error: 'Campos obrigatórios (nome, função, cod_cracha, turno) estão faltando.' });
    }

    const query = `
        INSERT INTO qualidade_calce_resptecnico_tp
        (cod_cracha, cracha, nome, funcao, telefone, numeracao, foto_url, blacklist, turno)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
    `;
    const values = [cod_cracha, cracha, nome, funcao, telefone, numeracao, foto_url, blacklist === '1' ? 1 : 0, turno]; // Adicionado 'turno'

    db.query(query, values, (err, result) => {
        if (err) {
            console.error('Erro ao inserir responsável técnico:', err);
            if (err.code === 'ER_DUP_ENTRY' || (err.sqlMessage && err.sqlMessage.includes('Duplicate entry'))) {
                return res.status(409).json({ error: 'Código de Crachá já existe para outro responsável técnico.' });
            }
            return res.status(500).json({ error: 'Erro ao salvar o responsável técnico.' });
        }
        res.status(201).json({ message: 'Responsável técnico salvo com sucesso!', id: result.insertId });
    });
});
// Rota GET para buscar todos os responsáveis técnicos
app.get('/api/responsaveis', authenticateToken, (req, res) => {
    const query = 'SELECT * FROM qualidade_calce_resptecnico_tp ORDER BY nome ASC';
    db.query(query, (err, results) => {
        if (err) {
            console.error('Erro ao buscar responsáveis técnicos:', err);
            return res.status(500).json({ error: 'Erro interno do servidor' });
        }
        res.status(200).json(results);
    });
});
// Rota GET para buscar um único responsável técnico pelo ID
app.get('/api/responsaveis/:id', authenticateToken, (req, res) => {
    const { id } = req.params;

    const query = 'SELECT * FROM qualidade_calce_resptecnico_tp WHERE id = ? LIMIT 1';

    db.query(query, [id], (err, results) => {
        if (err) {
            console.error('Erro ao buscar responsável técnico por ID: ', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        if (results.length > 0) {
            res.status(200).json(results[0]);
        } else {
            res.status(404).json({ error: 'Responsável técnico não encontrado.' });
        }
    });
});
// Rota PUT para atualizar um responsável técnico existente
app.put('/api/responsaveis/:id', authenticateToken, uploadResponsaveis.single('foto'), (req, res) => { // Usando uploadResponsaveis
    const { id } = req.params;
    const { cod_cracha, cracha, nome, funcao, telefone, numeracao, blacklist, foto_url_existente, turno } = req.body; // Adicionado 'turno' aqui

    let foto_url = req.file ? path.join('uploads', 'responsaveis_fotos', req.file.filename).replace(/\\/g, "/") : foto_url_existente;

    // ✅ CORREÇÃO AQUI: Usando `typeof` ou verificando diretamente a variável `foto_url_existente`
    if (req.file) { // Se uma nova foto foi enviada
        db.query('SELECT foto_url FROM qualidade_calce_resptecnico_tp WHERE id = ?', [id], (err, results) => {
            if (!err && results.length > 0 && results[0].foto_url) {
                const oldFotoPath = path.join(__dirname, results[0].foto_url);
                if (fs.existsSync(oldFotoPath)) {
                    fs.unlink(oldFotoPath, (unlinkErr) => {
                        if (unlinkErr) console.error('Erro ao deletar foto antiga do responsável:', unlinkErr);
                    });
                }
            }
        });
    } else if (foto_url_existente === 'null' || foto_url_existente === '') { // ✅ CORRIGIDO: Agora verifica se o VALOR é 'null' ou vazio
        foto_url = null;
        db.query('SELECT foto_url FROM qualidade_calce_resptecnico_tp WHERE id = ?', [id], (err, results) => {
            if (!err && results.length > 0 && results[0].foto_url) {
                const oldFotoPath = path.join(__dirname, results[0].foto_url);
                if (fs.existsSync(oldFotoPath)) {
                    fs.unlink(oldFotoPath, (unlinkErr) => {
                        if (unlinkErr) console.error('Erro ao deletar foto antiga do responsável:', unlinkErr);
                    });
                }
            }
        });
    }

    // Validação de campos obrigatórios
    if (!nome || !funcao || !cod_cracha || !turno) { // Validação com 'turno'
        return res.status(400).json({ error: 'Campos obrigatórios (nome, função, cod_crachá, turno) estão faltando.' });
    }

    const query = `
        UPDATE qualidade_calce_resptecnico_tp SET
        cod_cracha = ?, cracha = ?, nome = ?, funcao = ?, telefone = ?, numeracao = ?, foto_url = ?, blacklist = ?, turno = ?
        WHERE id = ?
    `; // Adicionado 'turno = ?' na query
    const values = [cod_cracha, cracha, nome, funcao, telefone, numeracao, foto_url, blacklist === '1' ? 1 : 0, turno, id]; // Adicionado 'turno' nos valores

    db.query(query, values, (err, result) => {
        if (err) {
            console.error('Erro ao atualizar responsável técnico:', err);
            if (err.code === 'ER_DUP_ENTRY' || (err.sqlMessage && err.sqlMessage.includes('Duplicate entry'))) {
                return res.status(409).json({ error: 'Código de Crachá já existe para outro responsável técnico.' });
            }
            return res.status(500).json({ error: 'Erro interno do servidor' });
        }
        if (result.affectedRows === 0) {
            return res.status(404).json({ error: 'Responsável técnico não encontrado' });
        }
        res.status(200).json({ message: 'Responsável técnico atualizado com sucesso!' });
    });
});
// Rota DELETE para remover um responsável técnico
app.delete('/api/responsaveis/:id', authenticateToken, (req, res) => {
    const { id } = req.params;

    // Primeiro, busca a URL da foto associada para deletar o arquivo físico
    db.query('SELECT foto_url FROM qualidade_calce_resptecnico_tp WHERE id = ?', [id], (err, results) => {
        if (err) {
            console.error('Erro ao buscar foto do responsável para deletar:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }

        const foto_url_to_delete = results.length > 0 ? results[0].foto_url : null;

        // Deleta o registro do banco de dados
        db.query('DELETE FROM qualidade_calce_resptecnico_tp WHERE id = ?', [id], (err, result) => {
            if (err) {
                console.error('Erro ao deletar responsável técnico:', err);
                return res.status(500).json({ error: 'Erro interno do servidor' });
            }
            if (result.affectedRows === 0) {
                return res.status(404).json({ error: 'Responsável técnico não encontrado' });
            }

            // Se uma foto_url existia e era um caminho válido, tenta deletar o arquivo físico
            if (foto_url_to_delete) {
                const absolutePath = path.join(__dirname, foto_url_to_delete);
                if (fs.existsSync(absolutePath)) {
                    fs.unlink(absolutePath, (unlinkErr) => {
                        if (unlinkErr) {
                            console.error('Erro ao deletar arquivo de foto do responsável:', unlinkErr);
                        }
                    });
                }
            }
            res.status(200).json({ message: 'Responsável técnico deletado com sucesso!' });
        });
    });
});
// Rota GET para buscar o nome do responsável pelo 'cod_cracha'
app.get('/api/qualidade/responsavel-calce/cod_cracha/:cod_cracha', (req, res) => {
    // Captura o valor do parâmetro 'cod_cracha' da URL
    const codCrachaParam = req.params.cod_cracha;

    console.log(`Requisição recebida para buscar responsável com cod_cracha: ${codCrachaParam}`);

    // Consulta SQL para buscar o nome na tabela qualidade_calce_resptecnico_tp
    // Nota: 'cod_cracha' está entre aspas invertidas se o nome da coluna no DB tiver caracteres especiais como espaço.
    // Se for 'cod_cracha' sem espaço ou caracteres especiais, as aspas invertidas podem ser removidas.
    const query = 'SELECT nome FROM qualidade_calce_resptecnico_tp WHERE `cod_cracha` = ?';

    db.query(query, [codCrachaParam], (err, results) => {
        if (err) {
            console.error('Erro ao executar consulta no banco de dados:', err);
            // Retorna um erro 500 em caso de falha na consulta
            return res.status(500).json({ error: 'Erro interno do servidor ao buscar responsável.' });
        }

        if (results.length > 0) {
            // Se um resultado foi encontrado, retorna o nome do responsável
            console.log('Responsável encontrado:', results[0].nome);
            res.status(200).json({ nome: results[0].nome });
        } else {
            // Se nenhum resultado foi encontrado
            console.log('Responsável não encontrado para cod_cracha:', codCrachaParam);
            res.status(404).json({ error: 'Responsável não encontrado para o código de crachá fornecido.' });
        }
    });
});

/*---------------------------------------------------------------Rotas Qualidade */'Modal Modelo'/*------------------------------------------------------------------*/

// Rota POST para adicionar uma nova marca/modelo
app.post('/api/qualidade/calce_marca_modelo/salva', authenticateToken, uploadMarcaModelo.single('foto'), (req, res) => {
    const { marca, modelo, construcao, combinacao } = req.body;
    const fotoPath = req.file ? `uploads/marca_modelo_fotos/${req.file.filename}` : null;

    if (!marca || !modelo || !construcao) {
        return res.status(400).json({ error: 'Marca, modelo e construção são obrigatórios.' });
    }

    const sql = `
        INSERT INTO qualidade_calce_marca_modelo_tp (marca, modelo, construcao, combinacao, foto_url)
        VALUES (?, ?, ?, ?, ?)
    `;
    db.query(sql, [marca, modelo, construcao, combinacao, fotoPath], (err, result) => {
        if (err) {
            console.error('Erro ao inserir marca/modelo:', err);
            if (fotoPath && fs.existsSync(path.join(__dirname, fotoPath))) {
                fs.unlinkSync(path.join(__dirname, fotoPath));
            }
            return res.status(500).json({ error: 'Erro interno do servidor ao salvar marca/modelo.' });
        }
        res.status(201).json({ message: 'Marca/modelo adicionada com sucesso!', id: result.insertId });
    });
});
// Rota PUT para atualizar uma marca/modelo existente
app.put('/api/qualidade/calce_marca_modelo/atualizar/:id', authenticateToken, uploadMarcaModelo.single('foto'), (req, res) => {
    const { id } = req.params;
    const { marca, modelo, construcao, combinacao, foto_url_existente } = req.body;

    if (!marca || !modelo || !construcao) {
        return res.status(400).json({ error: 'Marca, modelo e construção são obrigatórios.' });
    }

    let fotoPath = foto_url_existente || null;
    if (req.file) {
        fotoPath = `uploads/marca_modelo_fotos/${req.file.filename}`;
        if (foto_url_existente && fs.existsSync(path.join(__dirname, foto_url_existente))) {
            fs.unlinkSync(path.join(__dirname, foto_url_existente));
        }
    } else if (foto_url_existente === '' || foto_url_existente === 'null') {
        if (foto_url_existente && fs.existsSync(path.join(__dirname, foto_url_existente))) {
            fs.unlinkSync(path.join(__dirname, foto_url_existente));
        }
        fotoPath = null;
    }

    const sql = `
        UPDATE qualidade_calce_marca_modelo_tp
        SET marca = ?, modelo = ?, construcao = ?, combinacao = ?, foto_url = ?
        WHERE id = ?
    `;
    db.query(sql, [marca, modelo, construcao, combinacao, fotoPath, id], (err, result) => {
        if (err) {
            console.error('Erro ao atualizar marca/modelo:', err);
            if (req.file && fs.existsSync(path.join(__dirname, req.file.path))) {
                fs.unlinkSync(path.join(__dirname, req.file.path));
            }
            return res.status(500).json({ error: 'Erro interno do servidor ao atualizar marca/modelo.' });
        }
        if (result.affectedRows === 0) {
            return res.status(404).json({ error: 'Marca/modelo não encontrada.' });
        }
        res.status(200).json({ message: 'Marca/modelo atualizada com sucesso!' });
    });
});
// Rota GET para obter todas as marcas/modelos
app.get('/api/qualidade/calce_marca_modelo/buscar', authenticateToken, (req, res) => {
    const sql = 'SELECT id, marca, modelo, construcao, combinacao, foto_url FROM qualidade_calce_marca_modelo_tp ORDER BY marca, modelo';
    db.query(sql, (err, results) => {
        if (err) {
            console.error('Erro ao buscar marcas/modelos:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        res.status(200).json(results);
    });
});
// Rota GET para obter uma marca/modelo por ID
app.get('/api/qualidade/calce_marca_modelo/buscar/:id', authenticateToken, (req, res) => {
    const { id } = req.params;
    const sql = 'SELECT id, marca, modelo, construcao, combinacao, foto_url FROM qualidade_calce_marca_modelo_tp WHERE id = ?';
    db.query(sql, [id], (err, result) => {
        if (err) {
            console.error('Erro ao buscar marca/modelo por ID:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        if (result.length === 0) {
            return res.status(404).json({ error: 'Marca/modelo não encontrada.' });
        }
        res.status(200).json(result[0]);
    });
});
// Rota DELETE para deletar uma marca/modelo por ID
app.delete('/api/qualidade/calce_marca_modelo/deletar/:id', authenticateToken, (req, res) => {
    const { id } = req.params;

    const selectSql = 'SELECT foto_url FROM qualidade_calce_marca_modelo_tp WHERE id = ?';
    db.query(selectSql, [id], (err, results) => {
        if (err) {
            console.error('Erro ao buscar foto_url para exclusão:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }

        if (results.length === 0) {
            return res.status(404).json({ error: 'Marca/modelo não encontrada para exclusão.' });
        }

        const fotoToDelete = results[0].foto_url;

        const deleteSql = 'DELETE FROM qualidade_calce_marca_modelo_tp WHERE id = ?';
        db.query(deleteSql, [id], (err, result) => {
            if (err) {
                console.error('Erro ao deletar marca/modelo:', err);
                return res.status(500).json({ error: 'Erro interno do servidor ao deletar marca/modelo.' });
            }
            if (result.affectedRows === 0) {
                return res.status(404).json({ error: 'Marca/modelo não encontrada para deletar.' });
            }

            if (fotoToDelete && fs.existsSync(path.join(__dirname, fotoToDelete))) {
                fs.unlink(path.join(__dirname, fotoToDelete), (unlinkErr) => {
                    if (unlinkErr) {
                        console.error('Erro ao deletar arquivo de foto:', unlinkErr);
                    }
                });
            }
            res.status(200).json({ message: 'Marca/modelo deletada com sucesso!' });
        });
    });
});
//Rota GET para Buscar marcas para o dropdonw
app.get('/api/qualidade/marcas', (req, res) => {
    const query = 'SELECT DISTINCT marca FROM qualidade_calce_marca_modelo_tp';
    db.query(query, (err, results) => {
        if (err) {
            console.error('Erro ao buscar marcas:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        const marcas = results.map(row => row.marca);
        res.json({ marcas });
    });
});
// Rota GET para Buscar modelo com base na marca para o dropdonw
app.get('/api/qualidade/modelos/:marca', (req, res) => {
    const marcaParam = req.params.marca;
    const query = 'SELECT modelo FROM qualidade_calce_marca_modelo_tp WHERE marca = ?';
    db.query(query, [marcaParam], (err, results) => {
        if (err) {
            console.error('Erro ao buscar modelos:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        const modelos = results.map(row => row.modelo);
        res.json({ modelos });
    });
});

/*---------------------------------------------------------------Rotas Qualidade */'Modal Teste Calce'/*------------------------------------------------------------------*/

// Rota POST Para Salvar Dados do Teste de Calce ---
app.post('/api/qualidade/salvar-calce', authenticateToken, uploadAvaliacaoCalce.fields(avaliacaoPhotoFields), (req, res) => {
    // Os campos de texto estão em req.body, e os arquivos de imagem em req.files
    const data = req.body;

    // Processa os caminhos dos arquivos de imagem que foram enviados
    const filePaths = {};
    if (req.files) {
        for (const fieldName in req.files) {
            const file = req.files[fieldName][0];
            filePaths[fieldName] = `uploads/calce_avaliacao_fotos/${file.filename}`;
        }
    }

    const {
        cod_cracha, cracha, nome, predio, setor, celula, turno, numeracao, telefone,
        responsavel_liberacao, marca, modelo,
        data_avaliacao_1, status_1, responsavel_avaliacao_1, avaliacao_tecnica_1,
        data_avaliacao_2, status_2, responsavel_avaliacao_2, avaliacao_tecnica_2,
        data_avaliacao_3, status_3, responsavel_avaliacao_3, avaliacao_tecnica_3
    } = data;

    const currentDateTime = moment().format('YYYY-MM-DD HH:mm:ss');

    // Função para formatar a data do formato DD/MM/YYYY para YYYY-MM-DD ou retornar null
    const formatarData = (dataString) => {
        if (!dataString) return null;
        const m = moment(dataString, 'DD/MM/YYYY');
        return m.isValid() ? m.format('YYYY-MM-DD') : null;
    };

    const dataSQL1 = formatarData(data_avaliacao_1);
    const dataSQL2 = formatarData(data_avaliacao_2);
    const dataSQL3 = formatarData(data_avaliacao_3);

    const query = `
        INSERT INTO qualidade_calce_db (
            cod_cracha, cracha, nome, predio, setor, celula, turno, numeracao, telefone,
            responsavel_liberacao, marca, modelo,
            data_avaliacao_1, status_1, responsavel_avaliacao_1, avaliacao_tecnica_1,
            foto_1_1, foto_1_2, foto_1_3,
            data_avaliacao_2, status_2, responsavel_avaliacao_2, avaliacao_tecnica_2,
            foto_2_1, foto_2_2, foto_2_3,
            data_avaliacao_3, status_3, responsavel_avaliacao_3, avaliacao_tecnica_3,
            foto_3_1, foto_3_2, foto_3_3,
            data_registro, ultimo_update
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    `;

    const values = [
        cod_cracha, cracha, nome, predio, setor, celula, turno, numeracao, telefone,
        responsavel_liberacao, marca, modelo,
        dataSQL1, status_1, responsavel_avaliacao_1, avaliacao_tecnica_1,
        filePaths['foto_1_1'] || null, filePaths['foto_1_2'] || null, filePaths['foto_1_3'] || null,
        dataSQL2, status_2, responsavel_avaliacao_2, avaliacao_tecnica_2,
        filePaths['foto_2_1'] || null, filePaths['foto_2_2'] || null, filePaths['foto_2_3'] || null,
        dataSQL3, status_3, responsavel_avaliacao_3, avaliacao_tecnica_3,
        filePaths['foto_3_1'] || null, filePaths['foto_3_2'] || null, filePaths['foto_3_3'] || null,
        currentDateTime,
        currentDateTime
    ];

    db.query(query, values, (err, result) => {
        if (err) {
            console.error('Erro ao inserir dados na qualidade_calce_db:', err);
            return res.status(500).json({
                error: 'Erro ao guardar dados do teste de calce.',
                details: err.message,
                sql_error_code: err.code
            });
        }
        res.status(201).json({ message: 'Dados do teste de calce guardados com sucesso!', id: result.insertId });
    });
});
// Rota GET para buscar todos os registros de teste de calce (AGORA COM FOTO DO USUÁRIO)
app.get('/api/qualidade/avaliacoes', authenticateToken, (req, res) => {
    // Query otimizada com LEFT JOIN para buscar a foto do usuário na mesma consulta
    const query = `
        SELECT 
            db.*, 
            u.foto_url 
        FROM 
            qualidade_calce_db AS db
        LEFT JOIN 
            qualidade_calce_users_tp AS u ON db.cod_cracha = u.cod_cracha
        ORDER BY 
            db.ultimo_update DESC
    `;
    db.query(query, (err, results) => {
        if (err) {
            console.error('Erro ao buscar avaliações de calce com fotos:', err);
            return res.status(500).json({ error: 'Erro interno do servidor ao buscar avaliações.' });
        }
        res.status(200).json(results);
    });
});
// Rota PUT para ATUALIZAR um registro de calce completo
app.put('/api/qualidade/calce_registros/:id', authenticateToken, uploadAvaliacaoCalce.fields(avaliacaoPhotoFields), async (req, res) => {
    try {
        const { id } = req.params;
        const incomingData = req.body;

        // 1. BUSCAR O REGISTRO EXISTENTE DO BANCO DE DADOS
        const [existingRecords] = await db.promise().query('SELECT * FROM qualidade_calce_db WHERE id = ?', [id]);

        if (existingRecords.length === 0) {
            return res.status(404).json({ error: 'Registro de calce não encontrado para atualização.' });
        }
        const existingData = existingRecords[0];

        // 2. MESCLAR DADOS: Os dados que chegam (incomingData) sobrescrevem os existentes.
        // Campos não enviados na requisição manterão seus valores antigos do banco.
        const fieldsToUpdate = { ...existingData, ...incomingData };

        // 3. PROCESSAR FOTOS
        for (const field of avaliacaoPhotoFields) {
            const key = field.name;
            const newFile = (req.files && req.files[key]) ? req.files[key][0] : null;
            const existingPath = fieldsToUpdate[`existing_${key}`]; // Pega do corpo da requisição

            if (newFile) {
                // Se um novo arquivo foi enviado, atualiza o caminho
                fieldsToUpdate[key] = `uploads/calce_avaliacao_fotos/${newFile.filename}`;
                // Deleta a foto antiga se ela existia
                const oldPhotoPath = existingData[key];
                if (oldPhotoPath && fs.existsSync(path.join(__dirname, oldPhotoPath))) {
                    fs.unlinkSync(path.join(__dirname, oldPhotoPath));
                    console.log(`Foto antiga deletada: ${oldPhotoPath}`);
                }
            } else if (existingPath === 'null' || existingPath === '' || existingPath === 'undefined') {
                // Se o frontend explicitamente pediu para remover a foto
                fieldsToUpdate[key] = null;
                const oldPhotoPath = existingData[key];
                if (oldPhotoPath && fs.existsSync(path.join(__dirname, oldPhotoPath))) {
                    fs.unlinkSync(path.join(__dirname, oldPhotoPath));
                    console.log(`Foto removida e deletada: ${oldPhotoPath}`);
                }
            }
            // Se não houver arquivo novo e não for para remover, o campo já está com o valor correto
            // vindo do 'existingData' na mesclagem inicial.

            // Deleta o campo temporário 'existing_key' para não tentar inseri-lo no BD
            delete fieldsToUpdate[`existing_${key}`];
        }

        // 4. ATUALIZAR TIMESTAMP E FORMATAR DATAS
        fieldsToUpdate.ultimo_update = moment().format('YYYY-MM-DD HH:mm:ss');

        const dateFields = ['data_avaliacao_1', 'data_avaliacao_2', 'data_avaliacao_3'];
        dateFields.forEach(dateField => {
            const dateValue = fieldsToUpdate[dateField];
            if (dateValue && typeof dateValue === 'string') {
                // Tenta converter de DD/MM/YYYY (do frontend) para YYYY-MM-DD (do DB)
                const m = moment(dateValue, 'DD/MM/YYYY');
                if (m.isValid()) {
                    fieldsToUpdate[dateField] = m.format('YYYY-MM-DD');
                } else {
                    // Se a data já estiver no formato do DB ou for inválida, não mexe ou define como null
                    const m2 = moment(dateValue, 'YYYY-MM-DD');
                    if (!m2.isValid()) {
                        fieldsToUpdate[dateField] = null;
                    }
                }
            } else if (dateValue === null || dateValue === undefined) {
                fieldsToUpdate[dateField] = null;
            }
        });

        // Remove o campo 'id' do objeto para não tentar atualizar a própria chave primária
        delete fieldsToUpdate.id;

        // 5. CONSTRUIR E EXECUTAR A QUERY
        const setClause = Object.keys(fieldsToUpdate)
            .map(key => `${key} = ?`)
            .join(', ');

        const values = [...Object.values(fieldsToUpdate), id]; // Adiciona o ID no final para a cláusula WHERE

        const query = `UPDATE qualidade_calce_db SET ${setClause} WHERE id = ?`;

        db.query(query, values, (err, result) => {
            if (err) {
                console.error(`Erro na query ao atualizar registro de calce com ID ${id}:`, err);
                return res.status(500).json({ error: 'Erro de banco de dados ao atualizar.', details: err.message });
            }
            if (result.affectedRows === 0) {
                return res.status(404).json({ error: 'Registro de calce não encontrado para atualização.' });
            }
            res.status(200).json({ message: 'Registro de calce atualizado com sucesso!' });
        });

    } catch (e) {
        console.error("Erro inesperado na rota PUT /api/qualidade/calce_registros/:id :", e);
        res.status(500).json({ error: 'Um erro inesperado ocorreu no servidor.', details: e.message });
    }
});
// URL: /api/qualidade/avaliacoes/:id
app.put('/api/qualidade/avaliacoes/:id', authenticateToken, (req, res) => {
    const { id } = req.params;
    const data = req.body;

    // Campos que podem ser atualizados
    const {
        status_1, responsavel_avaliacao_1, avaliacao_tecnica_1,
        status_2, responsavel_avaliacao_2, avaliacao_tecnica_2,
        status_3, responsavel_avaliacao_3, avaliacao_tecnica_3
        // Adicione aqui outros campos de texto se precisar que sejam editáveis
    } = data;

    // Adiciona a data/hora atual para o campo de último update
    const ultimoUpdate = moment().format('YYYY-MM-DD HH:mm:ss');

    const query = `
        UPDATE qualidade_calce_db SET
            status_1 = ?, responsavel_avaliacao_1 = ?, avaliacao_tecnica_1 = ?,
            status_2 = ?, responsavel_avaliacao_2 = ?, avaliacao_tecnica_2 = ?,
            status_3 = ?, responsavel_avaliacao_3 = ?, avaliacao_tecnica_3 = ?,
            ultimo_update = ?
        WHERE id = ?
    `;

    const values = [
        status_1, responsavel_avaliacao_1, avaliacao_tecnica_1,
        status_2, responsavel_avaliacao_2, avaliacao_tecnica_2,
        status_3, responsavel_avaliacao_3, avaliacao_tecnica_3,
        ultimoUpdate,
        id
    ];

    db.query(query, values, (err, result) => {
        if (err) {
            console.error(`Erro ao atualizar avaliação com ID ${id}:`, err);
            return res.status(500).json({ error: 'Erro interno do servidor ao atualizar a avaliação.' });
        }
        if (result.affectedRows === 0) {
            return res.status(404).json({ error: 'Avaliação não encontrada.' });
        }
        res.status(200).json({ message: 'Avaliação atualizada com sucesso!' });
    });
});
// Rota DELETE para remover um registro de calce e suas fotos
app.delete('/api/qualidade/calce_registros/:id', authenticateToken, (req, res) => {
    const { id } = req.params;

    // 1. Buscar o registro para obter os caminhos das fotos
    db.query('SELECT * FROM qualidade_calce_db WHERE id = ?', [id], (err, results) => {
        if (err) {
            console.error('Erro ao buscar registro de calce para deletar:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        if (results.length === 0) {
            return res.status(404).json({ error: 'Registro não encontrado.' });
        }

        const recordToDelete = results[0];

        // 2. Deletar o registro do banco de dados
        db.query('DELETE FROM qualidade_calce_db WHERE id = ?', [id], (deleteErr, deleteResult) => {
            if (deleteErr) {
                console.error('Erro ao deletar registro de calce do banco de dados:', deleteErr);
                return res.status(500).json({ error: 'Erro ao deletar o registro do banco de dados.' });
            }
            if (deleteResult.affectedRows === 0) {
                // Isso não deve acontecer se a busca anterior funcionou, mas é uma boa verificação
                return res.status(404).json({ error: 'Registro não encontrado para deletar.' });
            }

            // 3. Se a exclusão do DB foi bem-sucedida, deletar os arquivos de foto
            const photoFields = [
                'foto_1_1', 'foto_1_2', 'foto_1_3',
                'foto_2_1', 'foto_2_2', 'foto_2_3',
                'foto_3_1', 'foto_3_2', 'foto_3_3'
            ];

            photoFields.forEach(field => {
                const photoPath = recordToDelete[field];
                if (photoPath) {
                    const absolutePath = path.join(__dirname, photoPath);
                    if (fs.existsSync(absolutePath)) {
                        fs.unlink(absolutePath, (unlinkErr) => {
                            if (unlinkErr) {
                                // Loga o erro mas não impede a resposta de sucesso,
                                // pois o registro principal foi deletado.
                                console.error(`Erro ao deletar o arquivo de foto ${absolutePath}:`, unlinkErr);
                            } else {
                                console.log(`Arquivo de foto deletado: ${absolutePath}`);
                            }
                        });
                    }
                }
            });

            res.status(200).json({ message: 'Registro de calce deletado com sucesso!' });
        });
    });
});

/*---------------------------------------------------------------Rotas Gerenciamento */'calendario.dart'/*------------------------------------------------------------------*/

app.get('/api/setores', authenticateToken, async (req, res) => {
    try {
        const connection = await db.promise();

        // A rota agora busca e retorna diretamente a lista da tabela de gerenciamento, sem sincronizar.
        const [allManagedSectors] = await connection.query(
            'SELECT id, nome_setor, cor_hex, ativo, parent_sector_id FROM gerenciamento_setores ORDER BY nome_setor ASC'
        );

        const setores = allManagedSectors.map(setor => ({
            ...setor,
            ativo: Boolean(setor.ativo)
        }));

        res.status(200).json(setores);

    } catch (err) {
        console.error('Erro ao buscar setores:', err);
        return res.status(500).json({ error: 'Erro interno do servidor ao processar setores.' });
    }
});
// Rota GET para BUSCAR todos os eventos de um mês/ano específico
app.get('/api/calendario/eventos/:ano/:mes', authenticateToken, (req, res) => {
    const { ano, mes } = req.params;

    const query = 'SELECT * FROM gerenciamento_calendario WHERE ano = ? AND mes = ? ORDER BY dia ASC';

    db.query(query, [ano, mes], (err, results) => {
        if (err) {
            console.error('Erro ao buscar eventos do calendário:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        res.status(200).json(results);
    });
});
// Rota POST para CRIAR ou ATUALIZAR um evento no calendário
app.post('/api/calendario/eventos', authenticateToken, (req, res) => {
    const { dia, mes, ano, titulo, cor_hex } = req.body;

    if (!dia || !mes || !ano || !titulo || !cor_hex) {
        return res.status(400).json({ error: 'Todos os campos são obrigatórios.' });
    }

    const query = `
        INSERT INTO gerenciamento_calendario (dia, mes, ano, titulo, cor_hex)
        VALUES (?, ?, ?, ?, ?)
        ON DUPLICATE KEY UPDATE titulo = VALUES(titulo), cor_hex = VALUES(cor_hex);
    `;

    db.query(query, [dia, mes, ano, titulo, cor_hex], (err, result) => {
        if (err) {
            console.error('Erro ao salvar evento no calendário:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }

        if (result.affectedRows > 0) {
            // ✅ ADICIONAR ESTA LINHA:
            broadcast(JSON.stringify({ type: 'SECTOR_UPDATE' }));

            const selectQuery = 'SELECT * FROM gerenciamento_calendario WHERE dia = ? AND mes = ? AND ano = ?';
            db.query(selectQuery, [dia, mes, ano], (selectErr, selectResults) => {
                if (selectErr || selectResults.length === 0) {
                    return res.status(500).json({ error: 'Não foi possível recuperar o evento salvo.' });
                }
                res.status(201).json({
                    message: 'Evento salvo com sucesso!',
                    evento: selectResults[0]
                });
            });
        } else {
            res.status(200).json({ message: 'Nenhuma alteração necessária.' });
        }
    });
});
// Rota DELETE para EXCLUIR um evento do calendário por ID
app.delete('/api/calendario/eventos/:id', authenticateToken, (req, res) => {
    const { id } = req.params;

    if (!id) {
        return res.status(400).json({ error: 'O ID do evento é obrigatório.' });
    }

    const query = 'DELETE FROM gerenciamento_calendario WHERE id = ?';

    db.query(query, [id], (err, result) => {
        if (err) {
            console.error('Erro ao excluir evento do calendário:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }

        if (result.affectedRows === 0) {
            return res.status(404).json({ error: 'Evento não encontrado.' });
        }

        // ✅ ADICIONAR ESTA LINHA:
        broadcast(JSON.stringify({ type: 'SECTOR_UPDATE' }));

        res.status(200).json({ message: 'Evento excluído com sucesso!' });
    });
});


app.get('/api/aniversariantes', authenticateToken, async (req, res) => {
    const { mes, dia } = req.query;

    if (!mes || isNaN(mes)) {
        return res.status(400).json({ error: 'O parâmetro "mes" é obrigatório e deve ser um número.' });
    }

    let query;
    let params = [parseInt(mes)];

    if (dia && !isNaN(dia)) {
        // Busca por dia específico
        query = `
            SELECT nome, DAY(data_nascimento) as dia_nascimento, chapa, descricao_setor
            FROM gerenciamento_calendario_colaboradores
            WHERE MONTH(data_nascimento) = ? AND DAY(data_nascimento) = ?
            ORDER BY nome ASC;
        `;
        params.push(parseInt(dia));
    } else {
        // Busca todos do mês
        query = `
            SELECT nome, DAY(data_nascimento) as dia_nascimento, chapa, descricao_setor
            FROM gerenciamento_calendario_colaboradores
            WHERE MONTH(data_nascimento) = ?
            ORDER BY DAY(data_nascimento), nome ASC;
        `;
    }

    try {
        const [results] = await db.promise().query(query, params);
        res.status(200).json(results);
    } catch (dbError) {
        res.status(500).json({ error: 'Erro interno do servidor.' });
    }
});
// ROTA PARA BUSCAR ANIVERSARIANTES DE EMPRESA DO DIA (COM LOGS DE DIAGNÓSTICO)
app.get('/api/aniversarios-empresa', authenticateToken, async (req, res) => {
    // LOG 1: Verifica se a requisição chegou na rota correta
    console.log('\n--- [LOG ROTA]: Requisição recebida em /api/aniversarios-empresa ---');

    const { mes, dia } = req.query;

    // LOG 2: Mostra os parâmetros recebidos
    console.log(`[LOG ROTA]: Parâmetros recebidos -> Mês: ${mes}, Dia: ${dia}`);

    if (!mes || isNaN(mes) || !dia || isNaN(dia)) {
        // LOG 3: Informa se a validação falhou
        console.error('[LOG ROTA - ERRO]: Validação falhou. Parâmetros ausentes ou inválidos.');
        return res.status(400).json({ error: 'Os parâmetros numéricos "mes" e "dia" são obrigatórios.' });
    }

    const query = `
        SELECT 
            nome, 
            data_admissao,
            (YEAR(CURDATE()) - YEAR(data_admissao)) as anos_de_empresa,
            descricao_setor
        FROM gerenciamento_calendario_colaboradores
        WHERE 
            MONTH(data_admissao) = ? AND DAY(data_admissao) = ?
            AND (YEAR(CURDATE()) - YEAR(data_admissao)) > 0
        ORDER BY anos_de_empresa DESC, nome ASC;
    `;

    try {
        const mesInt = parseInt(mes);
        const diaInt = parseInt(dia);

        // LOG 4: Mostra a query e os valores que serão executados no banco
        console.log(`[LOG ROTA]: Executando query no banco com Mês: ${mesInt}, Dia: ${diaInt}`);

        const [results] = await db.promise().query(query, [mesInt, diaInt]);

        // LOG 5: Mostra quantos resultados a query retornou
        console.log(`[LOG ROTA]: Query executada com sucesso. ${results.length} resultado(s) encontrado(s).`);

        res.status(200).json(results);

    } catch (dbError) {
        // LOG 6: Captura e mostra qualquer erro que o banco de dados possa retornar
        console.error('[LOG ROTA - ERRO DB]: Erro ao buscar aniversariantes de empresa:', dbError);
        res.status(500).json({ error: 'Erro interno do servidor.' });
    }
});

/*---------------------------------------------------------------Rotas Gerenciamento */'gerenciar_calendario.dart'/*------------------------------------------------------------------*/

// Rota POST para CRIAR um novo setor (agora com parent_sector_id)
app.post('/api/setores', authenticateToken, (req, res) => {
    const { nome_setor, cor_hex, parent_sector_id } = req.body;
    if (!nome_setor || !cor_hex) {
        return res.status(400).json({ error: 'Nome e cor do setor são obrigatórios.' });
    }

    const query = 'INSERT INTO gerenciamento_setores (nome_setor, cor_hex, ativo, parent_sector_id) VALUES (?, ?, 1, ?)';

    db.query(query, [nome_setor, cor_hex, parent_sector_id || null], (err, result) => {
        if (err) {
            if (err.code === 'ER_DUP_ENTRY') {
                return res.status(409).json({ error: 'Já existe um setor com este nome.' });
            }
            console.error('Erro ao criar setor:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }

        res.status(201).json({ message: 'Setor criado com sucesso!', insertedId: result.insertId });
        broadcast(JSON.stringify({ type: 'SECTOR_UPDATE' }));
    });
});

// Rota PUT para ATUALIZAR um setor (agora com parent_sector_id)
app.put('/api/setores/:id', authenticateToken, (req, res) => {
    const { id } = req.params;
    const { nome_setor, cor_hex, parent_sector_id } = req.body;

    if (!nome_setor || !cor_hex) {
        return res.status(400).json({ error: 'Nome e cor do setor são obrigatórios.' });
    }

    const getOldNameQuery = 'SELECT nome_setor FROM gerenciamento_setores WHERE id = ?';
    db.query(getOldNameQuery, [id], (err, results) => {
        if (err || results.length === 0) {
            return res.status(404).json({ error: 'Setor não encontrado para obter o nome antigo.' });
        }
        const old_nome_setor = results[0].nome_setor;

        const updateSetorQuery = 'UPDATE gerenciamento_setores SET nome_setor = ?, cor_hex = ?, parent_sector_id = ? WHERE id = ?';

        db.query(updateSetorQuery, [nome_setor, cor_hex, parent_sector_id || null, id], (updateErr, updateResult) => {
            if (updateErr) {
                return res.status(500).json({ error: 'Erro interno do servidor ao atualizar setor.' });
            }
            if (updateResult.affectedRows === 0) {
                return res.status(404).json({ error: 'Setor não encontrado para atualizar.' });
            }

            // A resposta é enviada primeiro para garantir que o cliente receba o feedback.
            res.status(200).json({ message: 'Setor atualizado com sucesso!' });

            // A notificação e a atualização dos eventos ocorrem em segundo plano.
            broadcast(JSON.stringify({ type: 'SECTOR_UPDATE' }));

            const queryUpdateEventos = 'UPDATE gerenciamento_calendario SET titulo = ?, cor_hex = ? WHERE titulo = ?';
            db.query(queryUpdateEventos, [nome_setor, cor_hex, old_nome_setor], (eventErr, eventResult) => {
                if (eventErr) {
                    console.error("Erro ao atualizar eventos no calendário:", eventErr);
                }
            });
        });
    });
});
//Rota PUT Rota específica para ativar/desativar um setor
app.put('/api/setores/:id/ativo', authenticateToken, (req, res) => {
    const { id } = req.params;
    const { ativo } = req.body;

    if (ativo === undefined || typeof ativo !== 'boolean') {
        return res.status(400).json({ error: "O campo 'ativo' (booleano) é obrigatório." });
    }

    const statusAtivo = ativo ? 1 : 0;
    const query = 'UPDATE gerenciamento_setores SET ativo = ? WHERE id = ?';

    db.query(query, [statusAtivo, id], (err, result) => {
        if (err) {
            console.error(`Erro ao atualizar status do setor ${id}:`, err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        if (result.affectedRows === 0) {
            return res.status(404).json({ error: 'Setor não encontrado.' });
        }

        res.status(200).json({ message: 'Status do setor atualizado com sucesso!' });
        broadcast(JSON.stringify({ type: 'SECTOR_UPDATE' }));
    });
});
// Rota DELETE para deletar um setor
app.delete('/api/setores/:id', authenticateToken, (req, res) => {
    const { id } = req.params;
    const query = 'DELETE FROM gerenciamento_setores WHERE id = ?';
    db.query(query, [id], (err, result) => {
        if (err) {
            console.error('Erro ao excluir setor:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        if (result.affectedRows === 0) {
            return res.status(404).json({ error: 'Setor não encontrado.' });
        }

        res.status(200).json({ message: 'Setor excluído com sucesso!' });
        broadcast(JSON.stringify({ type: 'SECTOR_UPDATE' }));
    });
});
//Rota PUT Para atualizar a cor de eventos de calendário por título (nome do setor)
app.put('/api/calendario/eventos/update-color-by-sector', authenticateToken, (req, res) => {
    const { old_title, new_color_hex } = req.body;

    if (!old_title || !new_color_hex) {
        return res.status(400).json({ error: 'Título antigo e nova cor hex são obrigatórios.' });
    }

    const query = 'UPDATE gerenciamento_calendario SET cor_hex = ? WHERE titulo = ?';

    db.query(query, [new_color_hex, old_title], (err, result) => {
        if (err) {
            console.error('Erro ao atualizar cor dos eventos do calendário por setor:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        res.status(200).json({ message: `Cores de ${result.affectedRows} eventos atualizadas com sucesso.` });
    });
});

/*---------------------------------------------------------------Rotas Gerenciamento */'gerenciar_usuarios.dart'/*------------------------------------------------------------------*/

app.get('/api/gerenciamento-setores', authenticateToken, (req, res) => {
    const query = 'SELECT id, nome_setor, cor_hex FROM gerenciamento_setores ORDER BY nome_setor ASC';
    db.query(query, (err, results) => {
        if (err) {
            console.error('Erro ao buscar lista de setores:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        res.status(200).json(results);
    });
});
// Rota GET para Buscar Todos os Usuários
app.get('/api/gerenciamento-presenca/setores', authenticateToken, (req, res) => {
    // MODIFICADO: Adicionado email_usuario e email_gerente
    const query = `
        SELECT 
            u.id, s.nome_setor, u.nome_usuario, u.cracha, u.cod_cracha, 
            u.predio, u.turno, u.marcas, u.setor_id, s.cor_hex,
            u.email_usuario, u.email_gerente
        FROM 
            gerenciamento_presenca_usuarios u
        LEFT JOIN 
            gerenciamento_setores s ON u.setor_id = s.id
        ORDER BY 
            u.nome_usuario ASC
    `;
    db.query(query, (err, results) => {
        if (err) {
            console.error('Erro ao buscar usuários:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.', sqlMessage: err.sqlMessage });
        }
        res.status(200).json(results);
    });
});
// Rota GET para Buscar um Único Usuário pelo ID
app.get('/api/gerenciamento-presenca/setores/:id', authenticateToken, (req, res) => {
    const { id } = req.params;
    // MODIFICADO: Adicionado email_usuario e email_gerente
    const query = `
        SELECT 
            u.id, s.nome_setor, u.nome_usuario, u.cracha, u.cod_cracha, 
            u.predio, u.turno, u.marcas, u.setor_id, s.cor_hex,
            u.email_usuario, u.email_gerente
        FROM 
            gerenciamento_presenca_usuarios u
        LEFT JOIN 
            gerenciamento_setores s ON u.setor_id = s.id
        WHERE u.id = ?
    `;
    db.query(query, [id], (err, results) => {
        if (err) {
            console.error('Erro ao buscar usuário:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.', sqlMessage: err.sqlMessage });
        }
        if (results.length === 0) { return res.status(404).json({ error: 'Usuário não encontrado.' }); }
        res.status(200).json(results[0]);
    });
});
// Rota POST para Criar Novo Usuário (MODIFICADA PARA MÚLTIPLOS TURNOS)
app.post('/api/gerenciamento-presenca/setores', authenticateToken, (req, res) => {
    const { setor_id, nome_usuario, cracha, cod_cracha, predio, turno, marcas, email_usuario, email_gerente } = req.body;

    if (!setor_id || !nome_usuario || !turno || turno.length === 0) {
        return res.status(400).json({ error: 'O nome do usuário, setor e pelo menos um turno são obrigatórios.' });
    }

    const turnoString = Array.isArray(turno) ? turno.join(',') : turno;

    const query = 'INSERT INTO gerenciamento_presenca_usuarios (setor_id, nome_usuario, cracha, cod_cracha, predio, turno, marcas, email_usuario, email_gerente) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)';
    db.query(query, [setor_id, nome_usuario, cracha || null, cod_cracha || null, predio || null, turnoString, marcas || null, email_usuario || null, email_gerente || null], (err, result) => {
        if (err) {
            if (err.code === 'ER_DUP_ENTRY') {
                return res.status(409).json({ error: `Já existe um registro com os dados fornecidos. Detalhe: ${err.sqlMessage}` });
            }
            console.error('Erro ao inserir usuário:', err);
            return res.status(500).json({ error: 'Erro interno do servidor ao criar usuário.', sqlMessage: err.sqlMessage });
        }
        res.status(201).json({ message: 'Usuário criado com sucesso!', insertedId: result.insertId });
        // <<< ALTERAÇÃO: Adicionada notificação WebSocket >>>
        broadcast(JSON.stringify({ type: 'SECTOR_UPDATE' }));
    });
});
// Rota PUT para Atualizar um Usuário Existente
app.put('/api/gerenciamento-presenca/setores/:id', authenticateToken, (req, res) => {
    const { id } = req.params;
    const { setor_id, nome_usuario, cracha, cod_cracha, predio, turno, marcas, email_usuario, email_gerente } = req.body;

    if (!setor_id || !nome_usuario || !turno || turno.length === 0) {
        return res.status(400).json({ error: 'O nome do usuário, setor e pelo menos um turno são obrigatórios.' });
    }

    const turnoString = Array.isArray(turno) ? turno.join(',') : turno;

    const query = `
        UPDATE gerenciamento_presenca_usuarios 
        SET setor_id = ?, nome_usuario = ?, cracha = ?, cod_cracha = ?, predio = ?, 
            turno = ?, marcas = ?, email_usuario = ?, email_gerente = ?
        WHERE id = ?
    `;
    db.query(query, [setor_id, nome_usuario, cracha, cod_cracha, predio, turnoString, marcas, email_usuario, email_gerente, id], (err, result) => {
        if (err) {
            if (err.code === 'ER_DUP_ENTRY') {
                return res.status(409).json({ error: `Já existe um registro com os dados fornecidos. Detalhe: ${err.sqlMessage}` });
            }
            console.error('Erro ao atualizar usuário:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.', sqlMessage: err.sqlMessage });
        }
        if (result.affectedRows === 0) {
            return res.status(404).json({ error: 'Usuário não encontrado.' });
        }
        res.status(200).json({ message: 'Usuário atualizado com sucesso!' });
        // <<< ALTERAÇÃO: Adicionada notificação WebSocket >>>
        broadcast(JSON.stringify({ type: 'SECTOR_UPDATE' }));
    });
});
//Rota DELETE para Excluir um Usuário
app.delete('/api/gerenciamento-presenca/setores/:id', authenticateToken, (req, res) => {
    const { id } = req.params;
    const query = 'DELETE FROM gerenciamento_presenca_usuarios WHERE id = ?';
    db.query(query, [id], (err, result) => {
        if (err) {
            console.error('Erro ao excluir usuário:', err);
            return res.status(500).json({ error: 'Erro interno do servidor ao excluir o usuário.' });
        }
        if (result.affectedRows === 0) { return res.status(404).json({ error: 'Usuário não encontrado.' }); }
        res.status(200).json({ message: 'Usuário excluído com sucesso!' });
        // <<< ALTERAÇÃO: Adicionada notificação WebSocket >>>
        broadcast(JSON.stringify({ type: 'SECTOR_UPDATE' }));
    });
});
// Rota GET para buscar todos os setores cadastrados
app.get('/api/gerenciamento-presenca/setores', authenticateToken, (req, res) => {

    const query = 'SELECT id, nome_setor, usuario_responsavel, cracha, cod_cracha, predio, turno FROM gerenciamento_presenca_setor ORDER BY nome_setor ASC';

    db.query(query, (err, results) => {
        if (err) {
            console.error('Erro ao buscar setores:', err);
            return res.status(500).json({ error: 'Erro interno do servidor ao buscar setores.' });
        }
        res.status(200).json(results);
    });
});

/*---------------------------------------------------------------Rotas Gerenciamento */'iniciar_gd.dart'/*------------------------------------------------------------------*/

// ROTA PARA BUSCAR PARTICIPANTE DO GD PELO CÓDIGO DO CRACHÁ
app.get('/api/gerenciamento-diario/participante', authenticateToken, (req, res) => {
    const { cod_cracha } = req.query;

    if (!cod_cracha) {
        return res.status(400).json({ error: 'O código do crachá é obrigatório.' });
    }

    const query = `
        SELECT 
            u.id, u.nome_usuario, u.email_usuario, u.email_gerente,
            u.turno, u.predio, u.marcas,
            s.nome_setor, s.cor_hex
        FROM 
            gerenciamento_presenca_usuarios u
        LEFT JOIN 
            gerenciamento_setores s ON u.setor_id = s.id
        WHERE u.cod_cracha = ?
    `;

    db.query(query, [cod_cracha], (err, results) => {
        if (err) {
            console.error('Erro ao buscar participante por cod_cracha:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        if (results.length === 0) {
            return res.status(404).json({ error: 'Participante não encontrado com este código de crachá.' });
        }
        res.status(200).json(results[0]);
    });
});
app.post('/api/gerenciamento-diario/iniciar', authenticateToken, async (req, res) => {
    // A função agora é async
    const registrado_por_id = req.user.id;
    const { data, marca, participante_id, turno } = req.body;

    if (!data || !marca || !participante_id || !turno) {
        return res.status(400).json({ error: 'Todos os campos (data, marca, participante_id, turno) são obrigatórios.' });
    }

    const query = `
        INSERT INTO gerenciamento_iniciar_gd (data, marca, registrado_por_id, participante_id, turno) 
        VALUES (?, ?, ?, ?, ?)
    `;
    const values = [data, marca, registrado_por_id, participante_id, turno];

    try {
        // Usando await para garantir que a operação do banco de dados termine
        const [result] = await db.promise().query(query, values);

        // Se a inserção foi bem-sucedida, o broadcast é chamado
        console.log(`[WEBSOCKET]: Registro de presença ID ${result.insertId} salvo. Enviando notificação PRESENCE_UPDATE.`);
        broadcast(JSON.stringify({ type: 'PRESENCE_UPDATE' }));

        // Por fim, a resposta de sucesso é enviada
        res.status(201).json({ message: 'Participação registrada com sucesso!', insertedId: result.insertId });

    } catch (err) {
        // Se ocorrer um erro, ele é capturado aqui
        console.error('Erro ao salvar participação no GD:', err);
        return res.status(500).json({ error: 'Erro interno do servidor ao salvar registro.' });
    }
});
// ROTA PARA VERIFICAR SE UM REGISTRO JÁ EXISTE (ATUALIZADA COM MARCA E TURNO)
app.get('/api/gerenciamento-diario/verificar-registro', authenticateToken, (req, res) => {
    // ✅ NOVO: Adicionado 'turno'
    const { participante_id, data, marca, turno } = req.query;

    // ✅ NOVO: Validação agora inclui a marca e o turno
    if (!participante_id || !data || !marca || !turno) {
        return res.status(400).json({ error: 'ID do participante, data, marca e turno são obrigatórios.' });
    }

    // ✅ NOVO: Query agora inclui a marca e o turno na verificação
    const query = `
        SELECT COUNT(*) as count 
        FROM gerenciamento_iniciar_gd 
        WHERE participante_id = ? AND DATE(data) = ? AND marca = ? AND turno = ?
    `;

    // ✅ NOVO: Parâmetros da query atualizados
    db.query(query, [participante_id, data, marca, turno], (err, results) => {
        if (err) {
            console.error('Erro ao verificar registro duplicado:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }

        const registroExiste = results[0].count > 0;

        if (registroExiste) {
            return res.status(409).json({ existe: true, message: 'Este participante já foi registrado nesta data para esta marca e turno.' });
        } else {
            return res.status(200).json({ existe: false });
        }
    });
});

/*---------------------------------------------------------------Rotas Gerenciamento */'gerenciamento_diario.dart'/*------------------------------------------------------------------*/

// ROTA PARA BUSCAR TODOS OS REGISTROS DE PARTICIPAÇÃO DO GD
app.get('/api/gerenciamento-diario/registros', authenticateToken, (req, res) => {
    // ✅ CORREÇÃO APLICADA AQUI
    const query = `
        SELECT 
            gd.id, 
            gd.data, 
            gd.marca, 
            gd.turno AS registro_turno, 
            p.nome_usuario AS participante_nome, 
            s.nome_setor AS participante_setor, 
            p.turno AS participante_turno_cadastro,
            reg_user.nome AS registrado_por_nome -- CORRIGIDO
        FROM 
            gerenciamento_iniciar_gd gd
        LEFT JOIN 
            gerenciamento_presenca_usuarios p ON gd.participante_id = p.id
        LEFT JOIN 
            gerenciamento_setores s ON p.setor_id = s.id
        LEFT JOIN 
            user_login reg_user ON gd.registrado_por_id = reg_user.id -- CORRIGIDO
        ORDER BY 
            gd.data DESC, gd.id DESC;
    `;

    db.query(query, (err, results) => {
        if (err) {
            console.error('Erro ao buscar registros do GD:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.', sqlMessage: err.sqlMessage });
        }
        res.status(200).json(results);
    });
});
// ROTA PARA ATUALIZAR (EDITAR) UM REGISTRO ESPECÍFICO (Adicionando turno)
app.put('/api/gerenciamento-diario/registros/:id', authenticateToken, (req, res) => {
    const { id } = req.params;
    const { data, marca, turno } = req.body;

    if (!data || !marca || !turno) {
        return res.status(400).json({ error: 'Data, marca e turno são obrigatórios para a atualização.' });
    }

    const query = `UPDATE gerenciamento_iniciar_gd SET data = ?, marca = ?, turno = ? WHERE id = ?`;

    db.query(query, [data, marca, turno, id], (err, result) => {
        if (err) {
            console.error('Erro ao atualizar registro do GD:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        if (result.affectedRows === 0) {
            return res.status(404).json({ error: 'Registro não encontrado.' });
        }

        res.status(200).json({ message: 'Registro atualizado com sucesso!' });
        broadcast(JSON.stringify({ type: 'PRESENCE_UPDATE' }));
    });
});
// ROTA PARA EXCLUIR UM REGISTRO ESPECÍFICO
app.delete('/api/gerenciamento-diario/registros/:id', authenticateToken, (req, res) => {
    const { id } = req.params;

    const query = `DELETE FROM gerenciamento_iniciar_gd WHERE id = ?`;

    db.query(query, [id], (err, result) => {
        if (err) {
            console.error('Erro ao excluir registro do GD:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        if (result.affectedRows === 0) {
            return res.status(404).json({ error: 'Registro não encontrado.' });
        }

        res.status(200).json({ message: 'Registro excluído com sucesso!' });
        broadcast(JSON.stringify({ type: 'PRESENCE_UPDATE' }));
    });
});

/*---------------------------------------------------------------Rotas Gerenciamento */'ata_ausentes_page.dart'/*------------------------------------------------------------------*/

// ROTA PARA BUSCAR USUÁRIOS PRESENTES (ATUALIZADA COM FILTROS E TURNO DA TABELA DE REGISTRO)
app.get('/api/gerenciamento-diario/presentes', authenticateToken, (req, res) => {
    // ✅ NOVO: 'turno_filtro' para evitar conflito com 'turno' da tabela gd
    const { data, marca, turno_filtro } = req.query;

    // ✅ NOVO: Validação com turno_filtro
    if (!data || !marca || !turno_filtro) {
        return res.status(400).json({ error: 'Data, marca e turno_filtro são obrigatórios.' });
    }

    const query = `
        SELECT
            gd.id, gd.marca, gd.turno, p.nome_usuario, s.nome_setor -- ✅ NOVO: Seleciona o turno da tabela de registros (gd.turno)
        FROM
            gerenciamento_iniciar_gd gd
        LEFT JOIN
            gerenciamento_presenca_usuarios p ON gd.participante_id = p.id
        LEFT JOIN
            gerenciamento_setores s ON p.setor_id = s.id
        WHERE
            DATE(gd.data) = ? AND gd.marca = ? AND gd.turno = ? -- ✅ NOVO: Filtra pelo turno da tabela de registros
        ORDER BY
            s.nome_setor, p.nome_usuario;
    `;

    db.query(query, [data, marca, turno_filtro], (err, results) => {
        if (err) {
            console.error('Erro ao buscar usuários presentes:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        res.status(200).json(results);
    });
});

// ROTA PARA BUSCAR USUÁRIOS AUSENTES (ATUALIZADA COM A REGRA DE SETOR INTEIRO)
app.get('/api/gerenciamento-diario/ausentes', authenticateToken, async (req, res) => {
    const { data, marca, turno_filtro } = req.query;

    if (!data || !marca || !turno_filtro) {
        return res.status(400).json({ error: 'Data, marca e turno_filtro são obrigatórios.' });
    }

    try {
        const connection = await db.promise().getConnection();

        // Passo 1: Encontra todos os setores que tiveram pelo menos uma presença no dia e turno especificados
        const [setoresComPresenca] = await connection.query(
            `SELECT DISTINCT s.id
             FROM gerenciamento_presenca_usuarios u
             JOIN gerenciamento_setores s ON u.setor_id = s.id
             JOIN gerenciamento_iniciar_gd gd ON u.id = gd.participante_id
             WHERE DATE(gd.data) = ? AND gd.marca = ? AND gd.turno = ?`,
            [data, marca, turno_filtro]
        );
        const setoresComPresencaIds = setoresComPresenca.map(s => s.id);

        // Passo 2: Encontra a lista de usuários que realmente compareceram no dia e turno
        const [usuariosPresentes] = await connection.query(
            `SELECT u.id
             FROM gerenciamento_presenca_usuarios u
             JOIN gerenciamento_iniciar_gd gd ON u.id = gd.participante_id
             WHERE DATE(gd.data) = ? AND gd.marca = ? AND gd.turno = ?`,
            [data, marca, turno_filtro]
        );
        const presentesIds = usuariosPresentes.map(u => u.id);

        // Passo 3: Filtra a lista de todos os usuários para encontrar os ausentes
        // Um usuário é ausente se:
        //   1) Ele não está na lista de presentes E o setor dele teve alguma presença
        //   2) O setor dele NÃO teve NENHUMA presença (falta geral do setor)
        const [ausentes] = await connection.query(
            `SELECT
                u.nome_usuario,
                s.nome_setor
             FROM
                gerenciamento_presenca_usuarios u
             LEFT JOIN
                gerenciamento_setores s ON u.setor_id = s.id
             WHERE
                (u.id NOT IN (?) AND u.setor_id IN (?))
                OR u.setor_id NOT IN (?)`,
            [presentesIds.length > 0 ? presentesIds : [0], setoresComPresencaIds.length > 0 ? setoresComPresencaIds : [0], setoresComPresencaIds.length > 0 ? setoresComPresencaIds : [0]]
        );

        connection.release();
        res.status(200).json(ausentes);

    } catch (err) {
        console.error('Erro ao buscar usuários ausentes:', err);
        res.status(500).json({ error: 'Erro interno do servidor.' });
    }
});

/*---------------------------------------------------------------Rotas Gerenciamento */'presenca.dart'/*------------------------------------------------------------------*/

// Rota GET Para buscar dados de presença (LÓGICA DE AGREGAÇÃO ATUALIZADA)
app.get('/api/gerenciamento-presenca/presenca', authenticateToken, async (req, res) => {
    const { mesAno, marca, turno } = req.query;

    if (!mesAno || !marca || !turno) {
        return res.status(400).json({ error: 'Parâmetros mesAno, marca e turno são obrigatórios.' });
    }

    const [ano, mes] = mesAno.split('-');
    const marcaBusca = `${marca}`;

    try {
        // 1. Pega TODOS os setores com seus pais
        const [todosSetores] = await db.promise().query('SELECT id, nome_setor, cor_hex, ativo, parent_sector_id FROM gerenciamento_setores ORDER BY nome_setor');

        // 2. Mapeia a hierarquia: child_id -> parent_id
        const childToParentMap = new Map();
        todosSetores.forEach(s => {
            if (s.parent_sector_id) {
                childToParentMap.set(s.id, s.parent_sector_id);
            }
        });

        // 3. Pega todos os registros de presença do mês/marca/turno, já incluindo o setor_id do participante
        const [presencasRaw] = await db.promise().query(
            `SELECT 
                p.setor_id,
                DATE_FORMAT(gd.data, '%d/%m') AS dia_mes
            FROM gerenciamento_iniciar_gd gd
            JOIN gerenciamento_presenca_usuarios p ON gd.participante_id = p.id
            WHERE 
                YEAR(gd.data) = ? AND MONTH(gd.data) = ? AND gd.marca = ? AND gd.turno = ?`,
            [ano, mes, marca, turno]
        );

        // 4. Cria um mapa de presença consolidado
        const presencasConsolidadas = new Map(); // Key: setor_id, Value: Set de dias presentes ('dd/MM')
        const diasComRegistros = new Set();

        presencasRaw.forEach(presenca => {
            let currentSetorId = presenca.setor_id;
            diasComRegistros.add(presenca.dia_mes);

            // Adiciona presença para o próprio setor
            if (!presencasConsolidadas.has(currentSetorId)) {
                presencasConsolidadas.set(currentSetorId, new Set());
            }
            presencasConsolidadas.get(currentSetorId).add(presenca.dia_mes);

            // Se o setor tem um pai, adiciona a presença para o pai também (agregação)
            if (childToParentMap.has(currentSetorId)) {
                const parentId = childToParentMap.get(currentSetorId);
                if (!presencasConsolidadas.has(parentId)) {
                    presencasConsolidadas.set(parentId, new Set());
                }
                presencasConsolidadas.get(parentId).add(presenca.dia_mes);
            }
        });

        // Ordena os dias do mês que tiveram algum registro
        const sortedDias = Array.from(diasComRegistros).sort((a, b) => a.localeCompare(b, undefined, { numeric: true }));

        // 5. Monta o resultado final apenas com os setores ativos e que não são filhos de ninguém (top-level)
        const finalResults = [];
        todosSetores
            .filter(s => s.ativo === 1 && s.parent_sector_id === null)
            .forEach(setor => {
                const presencasDoSetor = {};
                const diasPresentes = presencasConsolidadas.get(setor.id) || new Set();

                // Verifica a presença em cada dia que teve registro
                sortedDias.forEach(dia => {
                    presencasDoSetor[dia] = diasPresentes.has(dia);
                });

                finalResults.push({
                    setor: setor.nome_setor,
                    cor_hex: setor.cor_hex,
                    presencas: presencasDoSetor
                });
            });

        res.status(200).json(finalResults);

    } catch (e) {
        console.error('Erro ao buscar dados de presença agregada:', e);
        res.status(500).json({ error: 'Erro interno do servidor.', details: e.message });
    }
});
// Rota GET Para buscar o setor responsável pelo dia atual no calendário
app.get('/api/calendario/hoje', authenticateToken, (req, res) => {
    const meses = [
        'Janeiro', 'Fevereiro', 'Março', 'Abril', 'Maio', 'Junho',
        'Julho', 'Agosto', 'Setembro', 'Outubro', 'Novembro', 'Dezembro'
    ];

    const hoje = new Date();
    const dia = hoje.getDate();
    const mes = meses[hoje.getMonth()];
    const ano = hoje.getFullYear();

    const query = 'SELECT titulo FROM gerenciamento_calendario WHERE dia = ? AND mes = ? AND ano = ? LIMIT 1';

    db.query(query, [dia, mes, ano], (err, results) => {
        if (err) {
            console.error('Erro ao buscar evento do dia atual:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        if (results.length > 0) {
            res.status(200).json({ setor_do_dia: results[0].titulo });
        } else {
            res.status(200).json({ setor_do_dia: null });
        }
    });
});

/*---------------------------------------------------------------Rotas Gerenciamento */'registrar_acao.dart'/*------------------------------------------------------------------*/

// ROTA PARA BUSCAR USUÁRIO DO GD PELO CÓDIGO DO CRACHÁ
app.get('/api/gerenciamento-diario/usuario-por-cod-cracha/:cod_cracha', authenticateToken, (req, res) => {
    const { cod_cracha } = req.params;

    if (!cod_cracha) {
        return res.status(400).json({ error: 'O código do crachá é obrigatório.' });
    }

    const query = 'SELECT nome_usuario FROM gerenciamento_presenca_usuarios WHERE cod_cracha = ? LIMIT 1';

    db.query(query, [cod_cracha], (err, results) => {
        if (err) {
            console.error('Erro ao buscar usuário por cod_cracha:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        if (results.length > 0) {
            res.status(200).json({ nome_usuario: results[0].nome_usuario });
        } else {
            res.status(404).json({ error: 'Usuário não encontrado.' });
        }
    });
});

// ROTA PARA REGISTRAR UMA NOVA AÇÃO NO PLANO DE AÇÃO
app.post('/api/plano-acao/registrar', authenticateToken, (req, res) => {
    const registrado_por_id = req.user.id;
    const { marcas, o_que, como, quem, quando } = req.body;
    if (!marcas || !o_que || !como || !quem || !quando) {
        return res.status(400).json({ error: 'Todos os campos são obrigatórios.' });
    }
    const [dia, mes, ano] = quando.split('/');
    const dataSQL = `${ano}-${mes}-${dia}`;
    const query = `
        INSERT INTO gerenciamento_planoacao_db 
            (marcas, o_que, como, quem, quando, registrado_por_id) 
        VALUES (?, ?, ?, ?, ?, ?)
    `;
    const values = [marcas, o_que, como, quem, dataSQL, registrado_por_id];
    db.query(query, values, (err, result) => {
        if (err) {
            console.error('Erro ao salvar plano de ação:', err);
            return res.status(500).json({ error: 'Erro interno do servidor ao salvar a ação.' });
        }
        console.log('[API /plano-acao/registrar]: Ação registrada. Enviando notificação PLANO_ACAO_UPDATE.');
        broadcast(JSON.stringify({ type: 'PLANO_ACAO_UPDATE' }));
        res.status(201).json({ message: 'Ação registrada com sucesso!', insertedId: result.insertId });
    });
});

// ROTA ATUALIZADA: Buscar usuários de gerenciamento de presença por múltiplas marcas
app.get('/api/gerenciamento/usuarios-por-marca', authenticateToken, (req, res) => {
    const { marcas } = req.query; // Ex: ?marcas=ASICS,FILA

    if (!marcas) {
        return res.status(400).json({ error: 'O parâmetro "marcas" é obrigatório.' });
    }

    const marcaList = marcas.split(',');
    if (marcaList.length === 0) {
        return res.status(200).json([]);
    }

    // Cria a parte da query que busca por cada marca na lista
    const findInSetConditions = marcaList.map(() => 'FIND_IN_SET(?, marcas) > 0').join(' OR ');

    const query = `
        SELECT 
            nome_usuario 
        FROM 
            gerenciamento_presenca_usuarios 
        WHERE 
            (${findInSetConditions}) OR marcas = 'ASICS,FILA,UMBRO'
        ORDER BY 
            nome_usuario ASC
    `;

    db.query(query, [marcaList], (err, results) => {
        if (err) {
            console.error('Erro ao buscar usuários por marca:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }

        // Usa um Set para garantir que os nomes sejam únicos e depois converte para array
        const nomes = [...new Set(results.map(user => user.nome_usuario))];
        res.status(200).json(nomes.sort());
    });
});

/*---------------------------------------------------------------Rotas Gerenciamento */'plano_acao.dart'/*------------------------------------------------------------------*/
// ROTA 1: BAIXAR PDF
app.post('/api/plano-acao/relatorio/pdf', authenticateToken, async (req, res) => {
    const { ids } = req.body;
    if (!ids || ids.length === 0) return res.status(400).json({ error: 'Nenhuma ação selecionada.' });

    try {
        const query = `SELECT * FROM gerenciamento_planoacao_db WHERE id IN (?) ORDER BY quando ASC`;
        const [acoes] = await db.promise().query(query, [ids]);

        if (acoes.length === 0) return res.status(404).json({ error: 'Ações não encontradas.' });

        const pdfBuffer = await gerarRelatorioPDF(acoes);

        res.setHeader('Content-Type', 'application/pdf');
        res.setHeader('Content-Disposition', 'attachment; filename=relatorio_acoes.pdf');
        res.send(pdfBuffer);

    } catch (error) {
        console.error('Erro ao gerar PDF:', error);
        res.status(500).json({ error: 'Erro interno ao gerar PDF: ' + error.message });
    }
});

// ROTA 2: ENVIAR EMAIL COM PDF
app.post('/api/plano-acao/relatorio/email', authenticateToken, async (req, res) => {
    const { ids, emails } = req.body;

    if (!ids || ids.length === 0 || !emails || emails.length === 0) {
        return res.status(400).json({ error: 'IDs e E-mails são obrigatórios.' });
    }

    try {
        const query = `SELECT * FROM gerenciamento_planoacao_db WHERE id IN (?) ORDER BY quando ASC`;
        const [acoes] = await db.promise().query(query, [ids]);

        if (acoes.length === 0) return res.status(404).json({ error: 'Ações não encontradas para envio.' });

        const pdfBuffer = await gerarRelatorioPDF(acoes);

        const mailOptions = {
            from: process.env.SMTP_USER || '"Sistema SIGA" <nao-responda@grupodass.com.br>',
            to: emails.join(', '),
            subject: `Relatório Plano de Ação - ${moment().format('DD/MM/YYYY')}`,
            html: `
                <div style="font-family: Arial, sans-serif;">
                    <h3 style="color: #DC143C;">Relatório de Plano de Ação</h3>
                    <p>Olá,</p>
                    <p>Segue em anexo o relatório solicitado contendo <strong>${acoes.length}</strong> ações.</p>
                    <br>
                    <p><em>Sistema SIGA - Gerado automaticamente</em></p>
                </div>
            `,
            attachments: [
                {
                    filename: `Plano_Acao_${moment().format('YYYYMMDD')}.pdf`,
                    content: pdfBuffer,
                    contentType: 'application/pdf'
                }
            ]
        };

        await transporter.sendMail(mailOptions);
        console.log(`[EMAIL] Relatório enviado para: ${emails.join(', ')}`);
        
        res.status(200).json({ message: 'E-mail enviado com sucesso!' });

    } catch (error) {
        console.error('Erro ao enviar e-mail:', error);
        res.status(500).json({ error: 'Falha ao processar envio de e-mail.' });
    }
});
// ROTA PARA BUSCAR TODAS AS AÇÕES DO PLANO DE AÇÃO
app.get('/api/plano-acao/acoes', authenticateToken, (req, res) => {
    const query = `
        SELECT
            pa.id,
            pa.marcas,
            pa.o_que,
            pa.como,
            pa.quem,
            DATE_FORMAT(pa.quando, '%Y-%m-%dT%H:%i:%s.000Z') AS quando,
            pa.status,
            pa.data_registro,
            registrador.nome AS registrado_por_nome,
            editor.nome AS ultima_edicao_por_nome,
            pa.data_ultima_edicao,
            pa.quem_concluiu,
            pa.descricao_conclusao,
            pa.descricao_follow  -- Novo: Adicionado campo de descrição do follow-up
        FROM
            gerenciamento_planoacao_db pa
        LEFT JOIN
            user_login registrador ON pa.registrado_por_id = registrador.id
        LEFT JOIN
            user_login editor ON pa.ultima_edicao_por_id = editor.id
        WHERE
            pa.is_deleted = 0
        ORDER BY
            FIELD(pa.status, 'Pendente', 'Em Andamento', 'Concluído'),
            pa.quando ASC
    `;

    db.query(query, (err, results) => {
        if (err) {
            console.error('Erro ao buscar planos de ação:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        const formattedResults = results.map(item => {
            if (item.data_ultima_edicao) {
                item.data_ultima_edicao = moment(item.data_ultima_edicao).format();
            }
            return item;
        });
        res.status(200).json(formattedResults);
    });
});

// ROTA PARA ATUALIZAR (EDITAR) UMA AÇÃO EXISTENTE
app.put('/api/plano-acao/acoes/:id', authenticateToken, (req, res) => {
    const { id } = req.params;
    const editorId = req.user.id;
    const { marcas, o_que, como, quem, quando, status, descricao_conclusao, quem_concluiu, descricao_follow } = req.body;

    if (!marcas || !o_que || !como || !quem || !quando || !status) {
        return res.status(400).json({ error: 'Os campos obrigatórios da ação não podem estar vazios.' });
    }

    const [dia, mes, ano] = quando.split('/');
    const dataSQL = `${ano}-${mes}-${dia}`;

    const fieldsToUpdate = {
        marcas,
        o_que,
        como,
        quem,
        quando: dataSQL,
        status,
        ultima_edicao_por_id: editorId,
        data_ultima_edicao: new Date(),
    };

    if (descricao_conclusao !== undefined) {
        fieldsToUpdate.descricao_conclusao = descricao_conclusao;
    }
    if (quem_concluiu !== undefined) {
        fieldsToUpdate.quem_concluiu = quem_concluiu;
    }
    if (descricao_follow !== undefined) {
        fieldsToUpdate.descricao_follow = descricao_follow;
    }

    const setClause = Object.keys(fieldsToUpdate).map(key => `\`${key}\` = ?`).join(', ');
    const values = Object.values(fieldsToUpdate);

    const query = `
        UPDATE gerenciamento_planoacao_db 
        SET ${setClause}
        WHERE id = ? AND is_deleted = 0
    `;
    const queryParams = [...values, id];

    db.query(query, queryParams, (err, result) => {
        if (err) {
            console.error('Erro ao atualizar plano de ação:', err);
            return res.status(500).json({ error: 'Erro interno do servidor ao atualizar a ação.' });
        }
        if (result.affectedRows === 0) {
            return res.status(404).json({ error: 'Ação não encontrada ou já excluída.' });
        }

        console.log(`[API /plano-acao/acoes/:id]: Ação ${id} atualizada. Enviando notificação PLANO_ACAO_UPDATE.`);
        broadcast(JSON.stringify({ type: 'PLANO_ACAO_UPDATE' }));

        res.status(200).json({ message: 'Ação atualizada com sucesso!' });
    });
});

// ROTA PARA "EXCLUIR" (SOFT DELETE) UMA AÇÃO
app.put('/api/plano-acao/acoes/:id/delete', authenticateToken, (req, res) => {
    const { id } = req.params;
    const { cod_cracha_delecao } = req.body;

    if (!cod_cracha_delecao) {
        return res.status(400).json({ error: 'Código do crachá de quem está deletando é obrigatório.' });
    }

    db.query('SELECT id FROM user_login WHERE cod_cracha = ?', [cod_cracha_delecao], (err, users) => {
        if (err) { return res.status(500).json({ error: 'Erro ao verificar o usuário para deleção.' }); }
        if (users.length === 0) { return res.status(404).json({ error: 'Usuário responsável pela exclusão não encontrado.' }); }

        const deletado_por_id = users[0].id;

        const query = `
            UPDATE gerenciamento_planoacao_db
            SET is_deleted = 1, deletado_por_id = ?, data_delecao = NOW()
            WHERE id = ?
        `;
        db.query(query, [deletado_por_id, id], (updateErr, result) => {
            if (updateErr) {
                console.error('Erro ao fazer soft delete da ação:', updateErr);
                return res.status(500).json({ error: 'Erro interno do servidor ao excluir a ação.' });
            }
            if (result.affectedRows === 0) {
                return res.status(404).json({ error: 'Ação não encontrada para exclusão.' });
            }

            // ✅ ADICIONADO PARA DEPURAÇÃO
            console.log(`[API /plano-acao/acoes/:id/delete]: Ação ${id} arquivada. Enviando notificação PLANO_ACAO_UPDATE.`);
            broadcast(JSON.stringify({ type: 'PLANO_ACAO_UPDATE' }));

            res.status(200).json({ message: 'Ação arquivada com sucesso!' });
        });
    });
});

app.put('/api/plano-acao/acoes/:id/status', authenticateToken, (req, res) => {
    const { id } = req.params;
    const { status, descricao_conclusao, quem_concluiu } = req.body;
    const editorId = req.user.id;

    if (!status || !descricao_conclusao || !quem_concluiu) {
        return res.status(400).json({ error: 'O novo status, o responsável pela conclusão e a descrição são obrigatórios.' });
    }

    const query = 'UPDATE gerenciamento_planoacao_db SET status = ?, descricao_conclusao = ?, quem_concluiu = ?, ultima_edicao_por_id = ?, data_ultima_edicao = NOW() WHERE id = ?';

    db.query(query, [status, descricao_conclusao, quem_concluiu, editorId, id], (err, result) => {
        if (err) {
            console.error('Erro ao atualizar status da ação:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        if (result.affectedRows === 0) {
            return res.status(404).json({ error: 'Ação não encontrada.' });
        }

        console.log(`[API /plano-acao/acoes/:id/status]: Status da ação ${id} atualizado. Enviando notificação PLANO_ACAO_UPDATE.`);
        broadcast(JSON.stringify({ type: 'PLANO_ACAO_UPDATE' }));

        res.status(200).json({ message: 'Status da ação atualizado com sucesso!' });
    });
});
/*---------------------------------------------------------------Rotas Gerenciamento */'projecao_page.dart'/*------------------------------------------------------------------*/

//ROTA EXISTENTE: BUSCAR PRÉDIOS (ORIGEM) PELO NOME DO GERENTE
app.get('/api/projecao/predios/:gerente', (req, res) => {
    const gerenteNome = req.params.gerente;

    if (!gerenteNome) {
        return res.status(400).json({
            error: 'O nome do gerente é obrigatório.'
        });
    }

    // ALTERADO: Tabela e colunas atualizadas conforme solicitado.
    // O filtro agora usa 'nome_gerente_celula' para corresponder ao nome enviado.
    const query = 'SELECT DISTINCT predio FROM PCPCA162 WHERE nome_gerente_celula = ? AND predio IS NOT NULL ORDER BY predio';

    db.query(query, [gerenteNome], (err, results) => {
        if (err) {
            console.error('Erro ao buscar prédios por gerente:', err);
            return res.status(500).json({
                error: 'Erro interno do servidor ao buscar prédios.'
            });
        }
        const predios = results.map((row) => row.predio);
        res.status(200).json(predios);
    });
});

// ✅ ROTA ATUALIZADA: BUSCAR SETORES (PROCESSOS) PELO NOME DO GERENTE
app.get('/api/projecao/setores/:gerente', (req, res) => {
    const gerenteNome = req.params.gerente;

    if (!gerenteNome) {
        return res.status(400).json({
            error: 'O nome do gerente é obrigatório.'
        });
    }

    // CORRIGIDO: 'Setor' foi mapeado para a coluna 'processo'.
    const query = 'SELECT DISTINCT processo FROM PCPCA162 WHERE nome_gerente_celula = ? AND processo IS NOT NULL ORDER BY processo';

    db.query(query, [gerenteNome], (err, results) => {
        if (err) {
            console.error('Erro ao buscar setores por gerente:', err);
            return res.status(500).json({
                error: 'Erro interno do servidor ao buscar setores.'
            });
        }
        // CORRIGIDO: Mapeado para a coluna 'processo'.
        const setores = results.map((row) => row.processo);
        res.status(200).json(setores);
    });
});

// ✅ ROTA ATUALIZADA: BUSCAR TURNOS PELO NOME DO GERENTE
app.get('/api/projecao/turnos/:gerente', (req, res) => {
    const gerenteNome = req.params.gerente;

    if (!gerenteNome) {
        return res.status(400).json({
            error: 'O nome do gerente é obrigatório.'
        });
    }

    // ALTERADO: Tabela e colunas atualizadas. 'turnos' foi mapeado para 'nome_turno'.
    const query = 'SELECT DISTINCT nome_turno FROM PCPCA162 WHERE nome_gerente_celula = ? AND nome_turno IS NOT NULL ORDER BY nome_turno';

    db.query(query, [gerenteNome], (err, results) => {
        if (err) {
            console.error('Erro ao buscar turnos por gerente:', err);
            return res.status(500).json({
                error: 'Erro interno do servidor ao buscar turnos.'
            });
        }
        // ALTERADO: Mapeado para a nova coluna 'nome_turno'.
        const turnos = results.map((row) => row.nome_turno);
        res.status(200).json(turnos);
    });
});

// ✅ ADICIONE ESTA NOVA ROTA NO LUGAR DA ANTIGA
app.get('/api/projecao/modelos/:marca', async (req, res) => {
    const marcaSelecionada = req.params.marca;

    // A URL do seu script do Google que você já testou
    const googleScriptUrl = `https://script.google.com/macros/s/AKfycbxNwXh_R8g4ZeHujJ4lXHyxgGI_eAyTZX2CtLycM9vr5e1jt84faE_FtuOcNOmEO-sqIg/exec?marca=${marcaSelecionada}`;

    console.log(`[PROXY] Redirecionando a chamada para: ${googleScriptUrl}`);

    try {
        // O servidor Node.js faz a chamada para a URL do seu script
        const response = await axios.get(googleScriptUrl);

        // Verifica se o script do Google retornou sucesso
        if (response.data && response.data.success === true) {
            // Envia os dados retornados pelo script de volta para o seu aplicativo Flutter
            res.status(200).json(response.data.data);
        } else {
            // Se o script do Google retornou um erro
            res.status(500).json({ error: 'O script do Google retornou um erro.', details: response.data.error });
        }
    } catch (err) {
        console.error('Erro ao chamar o Google Apps Script:', err.message);
        res.status(500).json({ error: 'Falha ao se comunicar com o serviço da planilha.' });
    }
});

// ✅ ADICIONE ESTA NOVA ROTA AO SEU SERVIDOR
app.get('/api/projecao/tempo', async (req, res) => {
    // Pega os parâmetros da query string da URL (?modelo=...&setor=...)
    const { modelo, setor } = req.query;

    // Validação para garantir que ambos os parâmetros foram enviados
    if (!modelo || !setor) {
        return res.status(400).json({ error: "Parâmetros 'modelo' e 'setor' são obrigatórios na requisição." });
    }

    // Substitua pela URL do seu script do Google
    // A URL agora é construída com os dois parâmetros
    const googleScriptUrl = `https://script.google.com/macros/s/AKfycbxNwXh_R8g4ZeHujJ4lXHyxgGI_eAyTZX2CtLycM9vr5e1jt84faE_FtuOcNOmEO-sqIg/exec?modelo=${encodeURIComponent(modelo)}&setor=${encodeURIComponent(setor)}`;

    console.log(`[PROXY] Redirecionando a chamada para: ${googleScriptUrl}`);

    try {
        const response = await axios.get(googleScriptUrl);
        if (response.data) {
            res.status(200).json(response.data);
        } else {
            res.status(500).json({ error: 'Resposta inesperada do script do Google.' });
        }
    } catch (err) {
        console.error('Erro ao chamar o Google Apps Script:', err.message);
        res.status(500).json({ error: 'Falha ao se comunicar com o serviço da planilha.' });
    }
});

// Rota para salvar uma nova projeção
app.post('/api/projecao/salvar', authenticateToken, (req, res) => {
    const {
        data_projecao,
        nome_gerente,
        predio,
        marca,
        processo,
        // ... outros campos ...
        registrado_por
    } = req.body;

    // <<< ALTERAÇÃO: Validação de 'nome_turno' removida e 'predio' adicionada >>>
    if (!data_projecao || !nome_gerente || !processo || !marca || !predio) {
        return res.status(400).json({ error: 'Campos obrigatórios (data, gerente, predio, processo, marca) estão faltando.' });
    }

    // O restante do seu código da rota continua aqui...
    // ...
    // ...
    const [dia, mes, ano] = data_projecao.split('/');
    const dataSQL = `${ano}-${mes.padStart(2, '0')}-${dia.padStart(2, '0')}`;
    const modelosJSON = JSON.stringify(req.body.modelos_projetados);
    const eficienciaNumerica = parseFloat(String(req.body.projecao_eficiencia).replace('%', '').replace(',', '.')) || 0;

    const query = `
        INSERT INTO gerenciamento_projecao_db (
            data_projecao, nome_gerente, predio, marca, processo, nome_turno,
            projecao_mo, faltas, emprestimos, total_pessoas,
            capacidade_setor, meta_corporativa, projecao_producao, justificativa,
            total_tempo_produzido, tempo_disponivel, projecao_eficiencia,
            modelos_projetados, registrado_por
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    `;

    const values = [
        dataSQL, req.body.nome_gerente, req.body.predio, req.body.marca, req.body.processo, req.body.nome_turno,
        req.body.projecao_mo, req.body.faltas, req.body.emprestimos, req.body.total_pessoas,
        req.body.capacidade_setor, req.body.meta_corporativa, req.body.projecao_producao, req.body.justificativa || null,
        req.body.total_tempo_produzido, req.body.tempo_disponivel, eficienciaNumerica,
        modelosJSON, req.body.registrado_por
    ];

    db.query(query, values, (err, result) => {
        if (err) {
            console.error('Erro ao salvar projeção no banco de dados:', err);
            return res.status(500).json({ error: 'Erro interno do servidor ao salvar a projeção.' });
        }
        res.status(201).json({ message: 'Projeção salva com sucesso!', id: result.insertId });
    });
});

// Rota MODIFICADA para buscar os dados consolidados para o dashboard de projeção
app.get('/api/projecao/metas-diarias', authenticateToken, async (req, res) => {
    const { data, marca } = req.query;

    if (!data) {
        return res.status(400).json({ error: "O parâmetro 'data' é obrigatório." });
    }

    try {
        const connection = await db.promise();

        // <<< ALTERAÇÃO AQUI: Busca da nova tabela de projeção >>>
        const [activeSectors] = await connection.query(
            `SELECT nome_setor FROM gerenciamento_setores_projecao WHERE ativo = 1`
        );
        const activeSectorNames = activeSectors.map(s => s.nome_setor);
        // <<< FIM DA ALTERAÇÃO >>>

        // Passo 1: Buscar a Meta de Produção da PCPCA037
        let metaProdQuery = `
            SELECT
                CASE WHEN UPPER(TRIM(nome_processo)) IN ('INJEÇÃO DIRETA', 'INJECAO DIRETA') THEN 'MONTAGEM' ELSE nome_processo END as setor,
                SUM(meta_producao_original) as meta_prod
            FROM PCPCA037
            WHERE data = ?
        `;
        const metaProdParams = [data];
        if (marca && marca !== 'Todos') {
            metaProdQuery += ` AND UPPER(marca) = ?`;
            metaProdParams.push(marca.toUpperCase());
        }
        metaProdQuery += ` GROUP BY setor`;
        const [metaProdData] = await connection.query(metaProdQuery, metaProdParams);

        // Passo 2: Buscar Projeções
        let projectionQuery = `
            SELECT
                CASE WHEN UPPER(TRIM(processo)) IN ('INJEÇÃO DIRETA', 'INJECAO DIRETA') THEN 'MONTAGEM' ELSE processo END as setor,
                SUM(projecao_producao) as projecao_prod,
                AVG(projecao_eficiencia) as projecao_efic
            FROM gerenciamento_projecao_db
            WHERE data_projecao = ?
        `;
        const projectionParams = [data];
        if (marca && marca !== 'Todos') {
            projectionQuery += ` AND (marca = ? OR UPPER(TRIM(processo)) IN ('CORTE', 'CORTE AUTOMATICO'))`;
            projectionParams.push(marca);
        }
        projectionQuery += ` GROUP BY setor`;
        const [projectionsData] = await connection.query(projectionQuery, projectionParams);

        // Passo 3: Buscar Metas de Eficiência
        let efficiencyQuery = `
            SELECT
                CASE WHEN UPPER(TRIM(setor)) IN ('INJEÇÃO DIRETA', 'INJECAO DIRETA') THEN 'MONTAGEM' ELSE setor END as setor,
                MAX(meta) as meta
            FROM metas_eficiencia
        `;
        const efficiencyParams = [];
        let whereClauses = [];
        if (marca && marca !== 'Todos') {
            whereClauses.push(`(marca = ? OR UPPER(TRIM(setor)) IN ('CORTE', 'CORTE AUTOMATICO'))`);
            efficiencyParams.push(marca);
        }
        if (whereClauses.length > 0) {
            efficiencyQuery += ` WHERE ${whereClauses.join(' AND ')}`;
        }
        efficiencyQuery += ` GROUP BY setor`;
        const [efficiencyGoals] = await connection.query(efficiencyQuery, efficiencyParams);

        // Passo 4: Buscar a PRODUÇÃO Realizada
        let realizadoProdQuery = `
            SELECT
                CASE WHEN UPPER(TRIM(nome_processo)) IN ('INJEÇÃO DIRETA', 'INJECAO DIRETA') THEN 'MONTAGEM' ELSE nome_processo END as setor,
                SUM(quantidade) as real_prod
            FROM PCPMV096
            WHERE data = ?
        `;
        const realizadoProdParams = [data];
        if (marca && marca !== 'Todos') {
            realizadoProdQuery += ` AND (marca = ? OR UPPER(TRIM(nome_processo)) IN ('CORTE', 'CORTE AUTOMATICO'))`;
            realizadoProdParams.push(marca);
        }
        realizadoProdQuery += ` GROUP BY setor`;
        const [realizadoProd] = await connection.query(realizadoProdQuery, realizadoProdParams);

        // Passo 5: Buscar a EFICIÊNCIA Realizada
        let realizadoEficQuery = `
            SELECT
                CASE WHEN UPPER(TRIM(setor)) IN ('INJEÇÃO DIRETA', 'INJECAO DIRETA') THEN 'MONTAGEM' ELSE setor END as setor,
                (SUM(CAST(tempo_real AS DECIMAL(10,4))) / NULLIF(SUM(CAST(tempo_disp AS DECIMAL(10,4))), 0)) as real_efic
            FROM PCPRE027
            WHERE data = ?
        `;
        const realizadoEficParams = [data];
        if (marca && marca !== 'Todos') {
            realizadoEficQuery += ` AND (marca = ? OR UPPER(TRIM(setor)) IN ('CORTE', 'CORTE AUTOMATICO'))`;
            realizadoEficParams.push(marca);
        }
        realizadoEficQuery += ` GROUP BY setor`;
        const [realizadoEfic] = await connection.query(realizadoEficQuery, realizadoEficParams);

        // Passo 6: Consolidar todos os dados
        let consolidatedData = activeSectorNames.map(setorName => {
            if (setorName === 'INJEÇÃO DIRETA' || setorName === 'INJECAO DIRETA') return null;
            if (!setorName) return null;

            const metaData = metaProdData.find(m => m.setor === setorName) || {};
            const projData = projectionsData.find(p => p.setor === setorName) || {};
            const eficData = efficiencyGoals.find(e => e.setor === setorName) || {};
            const realProdData = realizadoProd.find(r => r.setor === setorName) || {};
            const realEficData = realizadoEfic.find(r => r.setor === setorName) || {};

            return {
                name: setorName,
                metaProd: parseFloat(metaData.meta_prod) || 0,
                metaEfic: parseFloat(eficData.meta) || 0,
                projProd: parseFloat(projData.projecao_prod) || 0,
                projEfic: parseFloat(projData.projecao_efic) || 0,
                realProd: parseFloat(realProdData.real_prod) || 0,
                realEfic: (parseFloat(realEficData.real_efic) || 0) * 100,
            };
        }).filter(item => item !== null);

        // Passo 7: Aplicar regras de herança de metas de produção
        const corteData = consolidatedData.find(d => d.name === 'CORTE');
        const montagemData = consolidatedData.find(d => d.name === 'MONTAGEM');

        if (corteData) {
            const almoxarifadoData = consolidatedData.find(d => d.name === 'ALMOXARIFADO');
            if (almoxarifadoData) {
                almoxarifadoData.metaProd = corteData.metaProd;
            }
        }

        if (montagemData) {
            const distribuicaoData = consolidatedData.find(d => d.name === 'DISTRIBUIÇÃO' || d.name === 'DISTRIBUICAO');
            if (distribuicaoData) {
                distribuicaoData.metaProd = montagemData.metaProd;
            }
        }

        let filteredData = consolidatedData;

        // Passo 8: Ordenar os dados
        const order = ['Almoxarifado', 'Corte Manual', 'Corte Automático', 'Serigrafia', 'Apoio', 'Bordados/orisol', 'Costura', 'Montagem', 'Distribuição'];
        filteredData.sort((a, b) => {
            const indexA = order.indexOf(a.name);
            const indexB = order.indexOf(b.name);
            if (indexA === -1 && indexB === -1) return a.name.localeCompare(b.name);
            if (indexA === -1) return 1;
            if (indexB === -1) return -1;
            return indexA - indexB;
        });

        res.status(200).json(filteredData);

    } catch (err) {
        console.error('Erro ao buscar dados consolidados de projeção:', err);
        res.status(500).json({ error: 'Erro interno do servidor.' });
    }
});

// ✅ NOVA ROTA: Buscar a lista de marcas para o filtro
app.get('/api/projecao/marcas', authenticateToken, async (req, res) => {
    try {
        const [marcas] = await db.promise().query(
            "SELECT DISTINCT marca FROM gerenciamento_projecao_db WHERE marca IS NOT NULL AND marca != '' ORDER BY marca"
        );
        res.status(200).json(marcas.map(m => m.marca));
    } catch (err) {
        console.error('Erro ao buscar lista de marcas:', err);
        res.status(500).json({ error: 'Erro interno do servidor.' });
    }
});

// Rota para fazer upload dos dados da planilha de Metas e Eficiência (BASE)
app.post('/api/tempos/upload-metas-eficiencia', authenticateToken, async (req, res) => {
    const data = req.body.data;

    if (!data || !Array.isArray(data)) {
        return res.status(400).json({ error: 'Formato de dados inválido.' });
    }

    const connection = await db.promise().getConnection();

    try {
        await connection.beginTransaction();
        await connection.query('DELETE FROM metas_eficiencia');

        const normalizeText = (text) => {
            if (typeof text !== 'string') return '';
            return text
                .trim()
                .normalize("NFD")
                .replace(/[\u0300-\u036f]/g, "")
                .toLowerCase();
        };

        const findKeyNormalized = (obj, keyToFind) => {
            const normalizedKeyToFind = normalizeText(keyToFind);
            return Object.keys(obj).find(key => normalizeText(key) === normalizedKeyToFind);
        };

        const filteredData = data.filter(row => {
            const metaKey = findKeyNormalized(row, 'META');
            const metaValue = metaKey ? row[metaKey] : null;
            return metaValue !== null && String(metaValue).trim() !== '';
        });

        if (filteredData.length === 0) {
            await connection.commit();
            connection.release();
            return res.status(200).json({ message: 'Nenhuma linha com dados de meta encontrada na planilha para upload.' });
        }

        const colunasDoBanco = [
            'gerente', 'setor', 'predio', 'marca', 'sub_marca', 'meta'
        ];
        const query = `INSERT INTO metas_eficiencia (${colunasDoBanco.join(', ')}) VALUES ?`;

        const parseDecimal = (value) => {
            if (value === null || value === undefined || String(value).trim() === '') return null;
            const cleanValue = String(value).replace(/\./g, '').replace(',', '.');
            const number = parseFloat(cleanValue);
            return isNaN(number) ? null : number;
        };

        const values = filteredData.map(row => {
            const gerenteKey = findKeyNormalized(row, 'GERENTE');
            const setorKey = findKeyNormalized(row, 'SETOR');
            const predioKey = findKeyNormalized(row, 'PREDIO');
            const marcaKey = findKeyNormalized(row, 'MARCA');
            const marcasKey = findKeyNormalized(row, 'MARCAS');
            const metaKey = findKeyNormalized(row, 'META');

            // Lógica para renomear o PRÉDIO
            let predioValue = predioKey ? row[predioKey] : null;
            if (typeof predioValue === 'string') {
                const predioNormalizado = normalizeText(predioValue);
                if (predioNormalizado === 'predio 01') {
                    predioValue = '01';
                } else if (predioNormalizado === 'predio 02') {
                    predioValue = '02';
                } else if (predioNormalizado === 'predio 03') {
                    predioValue = '03';
                }
            }

            // <<< INÍCIO DA NOVA ALTERAÇÃO PARA RENOMEAR O SETOR >>>
            let setorValue = setorKey ? row[setorKey] : null;
            if (typeof setorValue === 'string') {
                const setorNormalizado = normalizeText(setorValue);
                if (setorNormalizado === 'alta-freq + fuse') {
                    setorValue = 'AGRUPAMENTO';
                }
            }
            // <<< FIM DA NOVA ALTERAÇÃO >>>

            return [
                gerenteKey ? row[gerenteKey] : null,
                setorValue, // Usa o valor transformado do setor
                predioValue, // Usa o valor transformado do prédio
                marcaKey ? row[marcaKey] : null,
                marcasKey ? row[marcasKey] : null,
                metaKey ? parseDecimal(row[metaKey]) : null
            ];
        });

        if (values.length > 0) {
            await connection.query(query, [values]);
        }

        await connection.commit();
        connection.release();

        res.status(201).json({
            message: `Dados da tabela foram substituídos com sucesso! ${values.length} registros de meta foram inseridos.`
        });
    } catch (dbError) {
        await connection.rollback();
        connection.release();
        console.error('Erro na transação ao substituir dados na tabela metas_eficiencia:', dbError);
        return res.status(500).json({ error: 'Erro ao salvar os dados no banco. A operação foi cancelada.', details: dbError.message });
    }
});

// Rota para fazer upload dos dados da planilha PCPCA022
app.post('/api/tempos/upload-pcpca022', authenticateToken, async (req, res) => {
    const data = req.body.data;

    if (!data || !Array.isArray(data)) {
        return res.status(400).json({ error: 'Formato de dados inválido.' });
    }

    const connection = await db.promise().getConnection();

    try {
        await connection.beginTransaction();
        await connection.query('DELETE FROM PCPCA022');

        const normalizeText = (text) => {
            if (typeof text !== 'string') return '';
            return text.trim().normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase();
        };

        const findKeyNormalized = (obj, keyToFind) => {
            const normalizedKeyToFind = normalizeText(keyToFind);
            return Object.keys(obj).find(key => normalizeText(key) === normalizedKeyToFind);
        };

        const colunasDoBanco = ['nome_processo', 'celula', 'turno', 'nome_turno', 'nome'];
        const query = `INSERT INTO PCPCA022 (${colunasDoBanco.join(', ')}) VALUES ?`;

        const values = [];
        for (const row of data) {
            const nomeProcessoKey = findKeyNormalized(row, 'Nome processo');
            const celulaKey = findKeyNormalized(row, 'Célula');
            const turnKey = findKeyNormalized(row, 'Turno');
            const nomeKey = findKeyNormalized(row, 'Nome marca');

            const turnoId = turnKey ? parseInt(row[turnKey]) : null;
            // <<< ALTERAÇÃO 1: Captura o valor da célula da linha atual >>>
            const celulaDaLinha = celulaKey ? parseInt(row[celulaKey]) : null;
            let nomeTurnoEncontrado = null;

            // <<< ALTERAÇÃO 2: A condição agora verifica se ambos, turno e célula, existem >>>
            if (turnoId && celulaDaLinha) {
                // <<< ALTERAÇÃO 3: A consulta SQL agora filtra por célula E turno >>>
                const [turnoResult] = await connection.query(
                    'SELECT nome_turno FROM PCPCA162 WHERE celula = ? AND turno = ? LIMIT 1',
                    [celulaDaLinha, turnoId] // Parâmetros atualizados
                );
                if (turnoResult.length > 0) {
                    nomeTurnoEncontrado = turnoResult[0].nome_turno;
                }
            }

            if (nomeTurnoEncontrado) {
                values.push([
                    nomeProcessoKey ? row[nomeProcessoKey] : null,
                    celulaDaLinha, // Usa a variável já capturada
                    turnoId,
                    nomeTurnoEncontrado,
                    nomeKey ? row[nomeKey] : null
                ]);
            }
        }


        if (values.length > 0) {
            await connection.query(query, [values]);
        }

        await connection.commit();
        connection.release();

        res.status(201).json({
            message: `Dados da tabela PCPCA022 foram substituídos com sucesso! ${values.length} registros válidos foram inseridos.`
        });
    } catch (dbError) {
        await connection.rollback();
        connection.release();
        console.error('Erro na transação ao substituir dados na tabela PCPCA022:', dbError);
        return res.status(500).json({ error: 'Erro ao salvar os dados no banco.', details: dbError.message });
    }
});

// Rota GET para buscar todos os setores da PROJEÇÃO (com sincronização automática)
app.get('/api/projecao/setores-gerenciamento', authenticateToken, async (req, res) => {
    try {
        const connection = await db.promise();

        // Passo 1: Buscar todos os setores únicos da tabela de produção (PCPRE027)
        const [operationalSectors] = await connection.query(
            "SELECT DISTINCT setor FROM PCPRE027 WHERE setor IS NOT NULL AND setor != ''"
        );
        const operationalSectorNames = operationalSectors.map(s => s.setor);

        // Passo 2: Sincronizar com a nova tabela de projeção
        if (operationalSectorNames.length > 0) {
            const valuesToInsert = operationalSectorNames.map(name => [name, 1]);
            const insertQuery = "INSERT IGNORE INTO gerenciamento_setores_projecao (nome_setor, ativo) VALUES ?";
            await connection.query(insertQuery, [valuesToInsert]);
        }

        // Passo 3: Buscar e retornar a lista completa da tabela de projeção
        const [allManagedSectors] = await connection.query(
            'SELECT id, nome_setor, ativo FROM gerenciamento_setores_projecao ORDER BY nome_setor ASC'
        );

        const setores = allManagedSectors.map(setor => ({
            ...setor,
            ativo: Boolean(setor.ativo)
        }));

        res.status(200).json(setores);

    } catch (err) {
        console.error('Erro ao buscar e sincronizar setores de projeção:', err);
        return res.status(500).json({ error: 'Erro interno do servidor ao processar setores de projeção.' });
    }
});

// Rota PUT para ativar/desativar um setor da PROJEÇÃO
app.put('/api/projecao/setores-gerenciamento/:id/ativo', authenticateToken, (req, res) => {
    const { id } = req.params;
    const { ativo } = req.body;

    if (ativo === undefined || typeof ativo !== 'boolean') {
        return res.status(400).json({ error: "O campo 'ativo' (booleano) é obrigatório." });
    }

    const statusAtivo = ativo ? 1 : 0;
    const query = 'UPDATE gerenciamento_setores_projecao SET ativo = ? WHERE id = ?';

    db.query(query, [statusAtivo, id], (err, result) => {
        if (err) {
            console.error(`Erro ao atualizar status do setor de projeção ${id}:`, err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        if (result.affectedRows === 0) {
            return res.status(404).json({ error: 'Setor de projeção não encontrado.' });
        }

        res.status(200).json({ message: 'Status do setor de projeção atualizado com sucesso!' });
    });
});

/*---------------------------------------------------------------Rotas Gerenciamento */'modal_projecao.dart'/*------------------------------------------------------------------*/

// ROTA ATUALIZADA: Soma as metas com base na Data, Prédio, Setor e Marca
app.get('/api/projecao/metas', async (req, res) => {
    // <<< ALTERAÇÃO: Adicionado 'marca' aos parâmetros esperados >>>
    const { data, predio, setor, marca } = req.query;

    // <<< ALTERAÇÃO: Validação agora inclui 'marca' >>>
    if (!data || !predio || !setor || !marca) {
        return res.status(400).json({ error: "Os parâmetros 'data', 'predio', 'setor' e 'marca' são obrigatórios." });
    }

    // <<< ALTERAÇÃO: Query SQL atualizada para incluir 'marca' no filtro WHERE >>>
    const query = `
        SELECT 
            SUM(meta_producao) as total_capacidade_setor, 
            SUM(meta_producao_original) as total_meta_corporativa
        FROM 
            PCPCA037 
        WHERE 
            data = ? AND 
            predio = ? AND 
            nome_processo = ? AND
            marca = ?;
    `;

    try {
        // <<< ALTERAÇÃO: Adicionado 'marca' aos parâmetros da query >>>
        db.query(query, [data, predio, setor, marca], (err, results) => {
            if (err) {
                console.error('Erro ao somar metas na tabela PCPCA037:', err);
                return res.status(500).json({ error: 'Erro interno do servidor ao consultar o banco de dados.' });
            }

            if (results.length > 0) {
                const capacidadeSetor = results[0].total_capacidade_setor || 0;
                const metaCorporativa = results[0].total_meta_corporativa || 0;

                res.status(200).json({
                    capacidade_setor: capacidadeSetor,
                    meta_corporativa: metaCorporativa
                });
            } else {
                res.status(404).json({ error: 'Nenhuma meta encontrada para os critérios selecionados.' });
            }
        });
    } catch (e) {
        console.error('Erro inesperado na rota /api/projecao/metas:', e);
        res.status(500).json({ error: 'Ocorreu um erro inesperado no servidor.' });
    }
});

/*---------------------------------------------------------------Rotas Gerenciamento */'modal_realizado_manual.dart'/*------------------------------------------------------------------*/

// Rota para BUSCAR um registro de realizado manual existente
app.get('/api/realizado-manual', authenticateToken, (req, res) => {
    const { data, setor, marca } = req.query;

    if (!data || !setor || !marca) {
        return res.status(400).json({ error: 'Os parâmetros data, setor e marca são obrigatórios.' });
    }

    // Adicionado TRIM() na coluna nome_processo para remover espaços e garantir que a busca funcione
    const query = `SELECT id, quantidade FROM PCPMV096 WHERE data = ? AND TRIM(nome_processo) = ? AND marca = ? LIMIT 1`;

    db.query(query, [data, setor, marca], (err, results) => {
        if (err) {
            console.error('Erro ao buscar realizado manual:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        if (results.length > 0) {
            res.status(200).json(results[0]);
        } else {
            res.status(404).json({ message: 'Nenhum registro encontrado para esta combinação.' });
        }
    });
});
// <<< ALTERAÇÃO 1 FIM >>>

// Rota para SALVAR ou ATUALIZAR (Upsert) o realizado manual
app.post('/api/realizado-manual/salvar', authenticateToken, (req, res) => {
    const { data, setor, marca, quantidade } = req.body;

    if (!data || !setor || !marca || quantidade == null) {
        return res.status(400).json({ error: 'Todos os campos são obrigatórios.' });
    }

    // Adicionado TRIM() na coluna nome_processo para garantir que a verificação encontre o registro correto
    const findQuery = `SELECT id FROM PCPMV096 WHERE data = ? AND TRIM(nome_processo) = ? AND marca = ? LIMIT 1`;
    db.query(findQuery, [data, setor, marca], (findErr, results) => {
        if (findErr) {
            console.error('Erro ao procurar registro existente:', findErr);
            return res.status(500).json({ error: 'Erro de banco de dados ao verificar registro.' });
        }

        if (results.length > 0) {
            // Se o registro EXISTE, faz um UPDATE
            const existingId = results[0].id;
            const updateQuery = `UPDATE PCPMV096 SET quantidade = ? WHERE id = ?`;
            db.query(updateQuery, [quantidade, existingId], (updateErr, updateResult) => {
                if (updateErr) {
                    console.error('Erro ao ATUALIZAR realizado manual:', updateErr);
                    return res.status(500).json({ error: 'Erro ao atualizar o registro.' });
                }
                res.status(200).json({ message: 'Realizado manual atualizado com sucesso!' });
            });
        } else {
            // Se o registro NÃO EXISTE, faz um INSERT
            const insertQuery = `INSERT INTO PCPMV096 (data, nome_processo, marca, quantidade) VALUES (?, ?, ?, ?)`;
            db.query(insertQuery, [data, setor, marca, quantidade], (insertErr, insertResult) => {
                if (insertErr) {
                    console.error('Erro ao INSERIR realizado manual:', insertErr);
                    return res.status(500).json({ error: 'Erro ao salvar o novo registro.' });
                }
                res.status(201).json({ message: 'Realizado manual salvo com sucesso!', id: insertResult.insertId });
            });
        }
    });
});

/* ---------------------------------------------------------- Rotas Planejamento*/'upload_page.dart' /*-------------------------------------------------------------------*/

// Rota para fazer upload dos dados de metas da planilha CSV (PCPCA037)
app.post('/api/planejamento/upload-metas-csv', authenticateToken, async (req, res) => {
    const data = req.body.data;

    if (!data || !Array.isArray(data)) {
        return res.status(400).json({ error: 'Formato de dados inválido ou vazio.' });
    }

    const colunasDoBanco = [
        'identificador', 'data', 'processo', 'nome_processo', 'celula', 'nome_celula',
        'turno', 'nome_turno', 'gerente', 'predio', 'marca', 'meta_producao', 'meta_eficiencia',
        'meta_producao_original', 'meta_eficiencia_original'
    ];

    const updateClause = colunasDoBanco
        .filter(col => col !== 'identificador')
        .map(c => `${c} = VALUES(${c})`)
        .join(', \n');

    const query = `
        INSERT INTO PCPCA037 (${colunasDoBanco.join(', ')})
        VALUES ?
        ON DUPLICATE KEY UPDATE
           ${updateClause};
    `;

    const connection = await db.promise().getConnection();

    try {
        await connection.beginTransaction();

        // <<< INÍCIO DA CORREÇÃO: Função de data robusta com moment.js >>>
        const formatarData = (dataInput) => {
            if (!dataInput) return null;

            // Tenta reconhecer os formatos mais comuns: DD/MM/YYYY, YYYY-MM-DD, e o formato padrão ISO
            const m = moment(dataInput, ['DD/MM/YYYY', 'YYYY-MM-DD', moment.ISO_8601], true);

            // Se a data for válida em um dos formatos, retorna no padrão do banco de dados
            if (m.isValid()) {
                return m.format('YYYY-MM-DD');
            }

            // Tenta uma última vez com new Date() caso seja um número de série do Excel
            const d = new Date(dataInput);
            if (!isNaN(d.getTime())) {
                return moment(d).format('YYYY-MM-DD');
            }

            return null; // Retorna nulo se não conseguir identificar a data
        };
        // <<< FIM DA CORREÇÃO >>>

        const determinarPredio = (nomeCelula) => {
            if (typeof nomeCelula !== 'string') return 'apoio';
            const celulaLower = nomeCelula.toLowerCase();
            if (celulaLower.includes('fab 1') || celulaLower.includes('agrupamento grp.1')) return '1';
            if (celulaLower.includes('fab 2') || celulaLower.includes('agrupamento grp.2')) return '2';
            if (celulaLower.includes('fab 3') || celulaLower.includes('agrupamento grp.3')) return '3';
            return 'apoio';
        };

        const values = [];

        const parseProducao = (valor) => {
            if (valor === null || valor === undefined) return 0;
            const valorStr = String(valor).trim();
            if (valorStr === '') return 0;

            let stringNumerica;

            if (valorStr.includes(',')) {
                stringNumerica = valorStr.replace(/\./g, '').replace(',', '.');
            } else {
                stringNumerica = valorStr;
            }

            const numeroFloat = parseFloat(stringNumerica);

            return isNaN(numeroFloat) ? 0 : parseInt(numeroFloat, 10);
        };

        for (const row of data) {
            const celulaDaLinha = row['Célula'] || row['celula'];
            let turnoDaLinha = row['Turno'];

            if (typeof turnoDaLinha === 'string') {
                turnoDaLinha = turnoDaLinha.replace(/Turno /i, '').trim();
            }

            let nomeGerenteEncontrado = null;
            let nomeTurnoBuscado = null;

            if (celulaDaLinha && turnoDaLinha) {
                const [gerenteResult] = await connection.query(
                    'SELECT nome_gerente_celula FROM PCPCA162 WHERE celula = ? AND turno = ? AND data_final IS NULL LIMIT 1',
                    [celulaDaLinha, turnoDaLinha]
                );
                if (gerenteResult.length > 0) {
                    nomeGerenteEncontrado = gerenteResult[0].nome_gerente_celula;
                }

                const [turnoResult] = await connection.query(
                    'SELECT nome_turno FROM PCPCA162 WHERE turno = ? LIMIT 1',
                    [turnoDaLinha]
                );
                if (turnoResult.length > 0) {
                    nomeTurnoBuscado = turnoResult[0].nome_turno;
                }
            }

            const nomeCelulaDaLinha = row['Nome da célula'];
            const valorPredio = determinarPredio(nomeCelulaDaLinha);

            let marcaEncontrada = null;
            if (celulaDaLinha && nomeTurnoBuscado) {
                const [marcaResult] = await connection.query(
                    'SELECT nome FROM PCPCA022 WHERE celula = ? AND nome_turno = ? LIMIT 1',
                    [celulaDaLinha, nomeTurnoBuscado]
                );
                if (marcaResult.length > 0) {
                    marcaEncontrada = marcaResult[0].nome;
                }
            }

            const metaProducao = parseProducao(row['Meta de produção']);
            const metaProducaoOriginal = parseProducao(row['Meta de produção (Original)']);

            values.push([
                String(row['Identificador']).trim(),
                formatarData(row['Data']), // Usando a nova função
                row['Processo'],
                row['Nome do processo'],
                celulaDaLinha,
                nomeCelulaDaLinha,
                turnoDaLinha,
                nomeTurnoBuscado,
                nomeGerenteEncontrado,
                valorPredio,
                marcaEncontrada,
                metaProducao,
                parseFloat(String(row['Meta de eficiência']).replace(',', '.').trim()) || 0,
                metaProducaoOriginal,
                parseFloat(String(row['Meta de eficiência (Original)']).replace(',', '.').trim()) || 0
            ]);
        }

        if (values.length > 0) {
            await connection.query(query, [values]);
        }

        await connection.commit();
        res.status(201).json({
            message: `Upload bem-sucedido! ${values.length} registros foram inseridos ou atualizados.`
        });
    } catch (dbError) {
        await connection.rollback();
        console.error('Erro ao inserir/atualizar dados na tabela PCPCA037:', dbError);
        return res.status(500).json({ error: 'Erro ao salvar os dados no banco.', details: dbError.message });
    } finally {
        connection.release();
    }
});

app.post('/api/gerenciamento-presenca/upload-usuarios', authenticateToken, async (req, res) => {
    // --- NOVO: Logs de diagnóstico ---
    console.log('[LOG]: Requisição recebida em /api/gerenciamento-presenca/upload-usuarios.');
    const data = req.body.data;

    // Verifica se os dados são válidos
    if (!data || !Array.isArray(data) || data.length === 0) {
        console.log('[LOG]: Erro - Formato de dados inválido ou arquivo vazio.');
        return res.status(400).json({ error: 'Formato de dados inválido ou arquivo vazio.' });
    }

    console.log(`[LOG]: ${data.length} registros de colaboradores recebidos.`);

    const connection = await db.promise().getConnection();

    try {
        console.log('[LOG]: Iniciando transação no banco de dados...');
        await connection.beginTransaction();

        // 1. Apagar todos os registros da tabela ANTES de inserir os novos
        console.log('[LOG]: Deletando registros existentes da tabela...');
        await connection.query('DELETE FROM gerenciamento_calendario_colaboradores');
        console.log('[LOG]: Registros existentes deletados com sucesso.');

        // 2. Definir as colunas e a query de inserção
        const dbColumns = [
            'chapa',
            'nome',
            'data_admissao',
            'data_nascimento',
            'descricao_setor',
        ];
        const query = `INSERT INTO gerenciamento_calendario_colaboradores (${dbColumns.join(', ')}) VALUES ?`;

        const values = [];
        for (const row of data) {

            // Função para tratar datas de forma robusta
            const parseDate = (dateValue) => {
                if (dateValue === null || dateValue === undefined || dateValue === '') {
                    return null;
                }

                // Se for um número (como vindo do Excel), trate como data serial
                if (typeof dateValue === 'number' && dateValue > 0) {
                    const excelDate = new Date(Date.UTC(0, 0, dateValue - 1));
                    if (moment(excelDate).isValid()) {
                        return moment(excelDate).format('YYYY-MM-DD');
                    }
                }

                // Trata strings nos formatos DD/MM/YYYY ou YYYY-MM-DD
                const valueAsString = String(dateValue).trim();
                const momentDate = moment(valueAsString, ['DD/MM/YYYY', 'YYYY-MM-DD'], true);
                if (momentDate.isValid()) {
                    return momentDate.format('YYYY-MM-DD');
                }

                return null;
            };

            const dataAdmissao = parseDate(row['admissao']);
            const dataNascimento = parseDate(row['dat_nasc']);
            const chapa = row['chapa']?.toString().trim() || null;
            const nome = row['nome']?.toString().trim() || null;
            const descricaoSetor = row['descricao_setor']?.toString().trim() || null;

            // Verifica se a linha tem dados válidos
            if (chapa && nome) {
                values.push([
                    chapa,
                    nome,
                    dataAdmissao,
                    dataNascimento,
                    descricaoSetor,
                ]);
            }
        }

        if (values.length > 0) {
            console.log(`[LOG]: Inserindo ${values.length} registros válidos...`);
            await connection.query(query, [values]);
            console.log('[LOG]: Registros inseridos com sucesso.');
        } else {
            console.log('[LOG]: Nenhum registro válido para inserir. A tabela foi limpa.');
        }

        await connection.commit();
        connection.release();

        broadcast(JSON.stringify({ type: 'SECTOR_UPDATE' }));
        console.log('[LOG]: Transação finalizada com sucesso. Resposta enviada ao cliente.');

        res.status(201).json({
            message: `Dados da tabela de colaboradores substituídos com sucesso! ${values.length} registros foram inseridos.`
        });
    } catch (dbError) {
        await connection.rollback();
        connection.release();
        console.error('[LOG]: Erro na transação. A operação foi cancelada. Detalhes:', dbError);
        // Garante que o erro de duplicidade seja tratado
        if (dbError.code === 'ER_DUP_ENTRY') {
            return res.status(409).json({ error: 'Erro: A coluna "chapa" não pode ter valores duplicados. Verifique sua planilha.' });
        }
        return res.status(500).json({ error: 'Erro ao salvar os dados no banco. A operação foi cancelada.', details: dbError.message });
    }
});

/* ---------------------------------------------------------- Rotas Tempos*/'outras_acoes_page.dart' /*-------------------------------------------------------------------*/

// Rota para fazer upload dos dados da planilha PCPCA162
app.post('/api/tempos/upload-pcpca162', authenticateToken, async (req, res) => {
    const data = req.body.data;

    if (!data || !Array.isArray(data) || data.length === 0) {
        return res.status(400).json({ error: 'Formato de dados inválido ou arquivo vazio.' });
    }

    const dadosFiltrados = data.filter(row => {
        const dataFinal = row['Data final'];
        return dataFinal == null || String(dataFinal).trim() === '';
    });

    if (dadosFiltrados.length === 0) {
        return res.status(200).json({ message: 'Nenhum registro novo para upload (sem "Data final" em branco).' });
    }

    // <<< ALTERAÇÃO INÍCIO: Corrigido o mapeamento de colunas com acentos >>>
    const mapaDeColunas = {
        'ï»¿ID': 'id_csv',
        'ID': 'id_csv',
        'Processo': 'processo',
        'Célula': 'celula',
        'CÃ©lula': 'celula', // Fallback
        'Turno': 'turno',
        'Nome da célula': 'nome_celula',
        'Nome da cÃ©lula': 'nome_celula', // Fallback
        'Setor de folha': 'setor_folha',
        'Setor Folha': 'setor_folha',
        'Nome do turno': 'nome_turno',
        'Data final': 'data_final',
        'Matrícula gerente célula': 'matricula_gerente_celula',
        'MatrÃ­cula gerente cÃ©lula': 'matricula_gerente_celula', // Fallback
        'Nome do gerente célula': 'nome_gerente_celula',
        'Nome do gerente cÃ©lula': 'nome_gerente_celula', // Fallback
        'Matrícula gerente marca': 'matricula_gerente_marca',
        'MatrÃ­cula gerente marca': 'matricula_gerente_marca', // Fallback
        'Nome do gerente marca': 'nome_gerente_marca'
    };
    // <<< ALTERAÇÃO FIM >>>

    const colunasDoBanco = [
        'id_csv', 'processo', 'celula', 'turno', 'nome_celula', 'setor_folha', 'nome_turno',
        'data_final', 'matricula_gerente_celula', 'nome_gerente_celula',
        'matricula_gerente_marca', 'nome_gerente_marca', 'predio'
    ];

    const updateClause = colunasDoBanco
        .filter(col => col !== 'id_csv')
        .map(c => `${c} = VALUES(${c})`)
        .join(', \n');

    const query = `
        INSERT INTO PCPCA162 (${colunasDoBanco.join(', ')})
        VALUES ?
        ON DUPLICATE KEY UPDATE ${updateClause};
    `;

    try {
        const formatarData = (dataInput) => {
            if (!dataInput || typeof dataInput !== 'string' || dataInput.trim() === '') return null;
            if (dataInput.includes('/')) {
                const parts = dataInput.split('/');
                if (parts.length === 3) {
                    const [dia, mes, ano] = parts;
                    if (dia && mes && ano && dia.length > 0 && mes.length > 0 && ano.length > 0) {
                        return `${ano}-${mes.padStart(2, '0')}-${dia.padStart(2, '0')}`;
                    }
                }
            }
            const d = new Date(dataInput);
            return isNaN(d.getTime()) ? null : d.toISOString().slice(0, 10);
        };

        const determinarPredio = (nomeCelula) => {
            if (typeof nomeCelula !== 'string') return 'apoio';
            const celulaLower = nomeCelula.toLowerCase();
            if (celulaLower.includes('fab 1') || celulaLower.includes('agrupamento grp.1')) return '1';
            if (celulaLower.includes('fab 2') || celulaLower.includes('agrupamento grp.2')) return '2';
            if (celulaLower.includes('fab 3') || celulaLower.includes('agrupamento grp.3')) return '3';
            return 'apoio';
        };

        const formatarNomeProprio = (nome) => {
            if (typeof nome !== 'string' || !nome) return null;
            return nome.toLowerCase().trim().split(' ').map(palavra =>
                palavra.charAt(0).toUpperCase() + palavra.slice(1)
            ).join(' ');
        };

        const values = dadosFiltrados.map(row => {
            const newRow = {};
            for (const csvHeader in mapaDeColunas) {
                if (row.hasOwnProperty(csvHeader)) {
                    const dbColumn = mapaDeColunas[csvHeader];
                    newRow[dbColumn] = row[csvHeader];
                }
            }

            newRow.predio = determinarPredio(newRow.nome_celula);

            newRow.nome_gerente_celula = formatarNomeProprio(newRow.nome_gerente_celula);

            return colunasDoBanco.map(col => {
                let val = newRow[col];
                if (col === 'data_final') return formatarData(val);
                if (col === 'nome_turno' && typeof val === 'string') {
                    return val.replace(/Turno /i, '').trim();
                }
                return val === '' ? null : val;
            });
        });

        const [result] = await db.promise().query(query, [values]);
        res.status(201).json({
            message: `Upload bem-sucedido! ${result.affectedRows} registros inseridos ou atualizados.`
        });
    } catch (dbError) {
        console.error('Erro ao inserir/atualizar dados na tabela PCPCA162:', dbError);
        return res.status(500).json({ error: 'Erro ao salvar os dados no banco.', details: dbError.message });
    }
});

// Rota para fazer upload dos dados da planilha PCPRE027
app.post('/api/tempos/upload-pcpre027', authenticateToken, async (req, res) => {
    const data = req.body.data;

    if (!data || !Array.isArray(data) || data.length === 0) {
        return res.status(400).json({ error: 'Formato de dados inválido ou arquivo vazio.' });
    }

    const dataDoRelatorio = data[0].data;
    if (!dataDoRelatorio) {
        return res.status(400).json({ error: 'Não foi possível determinar a data do relatório a partir da planilha.' });
    }

    const connection = await db.promise().getConnection();

    try {
        await connection.beginTransaction();

        const formatarData = (dataInput) => {
            if (!dataInput || typeof dataInput !== 'string' || dataInput.trim() === '') return null;
            const parts = dataInput.split('/');
            if (parts.length === 3) {
                const [dia, mes, ano] = parts;
                return `${ano}-${mes.padStart(2, '0')}-${dia.padStart(2, '0')}`;
            }
            return null;
        };

        const dataParaDeletar = formatarData(dataDoRelatorio);
        if (dataParaDeletar) {
            await connection.query('DELETE FROM PCPRE027 WHERE data = ?', [dataParaDeletar]);
        }

        // <<< ALTERAÇÃO 1: Adicionada a coluna 'marca' >>>
        const colunasDoBanco = ['data', 'celula', 'turno', 'qtde_prod', 'setor', 'gerente', 'marca', 'tempo_disp', 'tempo_real', 'e_real'];
        const query = `INSERT INTO PCPRE027 (${colunasDoBanco.join(', ')}) VALUES ?`;

        const values = [];
        for (const row of data) {
            const celulaDaLinha = row.celula;
            let turnoDaLinha = row.turno;

            if (typeof turnoDaLinha === 'string') {
                turnoDaLinha = turnoDaLinha.replace(/Turno /i, '').trim();
            }

            let nomeGerenteEncontrado = null;
            if (celulaDaLinha && turnoDaLinha) {
                const [gerenteResult] = await connection.query(
                    'SELECT nome_gerente_celula FROM PCPCA162 WHERE celula = ? AND nome_turno = ? LIMIT 1',
                    [celulaDaLinha, turnoDaLinha]
                );
                if (gerenteResult.length > 0) {
                    nomeGerenteEncontrado = gerenteResult[0].nome_gerente_celula;
                }
            }

            // <<< ALTERAÇÃO 2: Lógica para buscar a marca na tabela PCPCA022 >>>
            let marcaEncontrada = null;
            if (celulaDaLinha && turnoDaLinha) {
                const [marcaResult] = await connection.query(
                    'SELECT nome FROM PCPCA022 WHERE celula = ? AND nome_turno = ? LIMIT 1',
                    [celulaDaLinha, turnoDaLinha]
                );
                if (marcaResult.length > 0) {
                    marcaEncontrada = marcaResult[0].nome;
                }
            }

            values.push([
                dataParaDeletar,
                row.celula,
                turnoDaLinha,
                parseInt(row.qtde_prod) || 0,
                row.setor,
                nomeGerenteEncontrado,
                marcaEncontrada, // Adiciona a marca encontrada
                row.tempo_disp,
                row.tempo_real,
                parseFloat(String(row.e_real).replace(',', '.')) || 0
            ]);
        }
        // <<< FIM DAS ALTERAÇÕES >>>

        if (values.length > 0) {
            await connection.query(query, [values]);
        }

        await connection.commit();
        connection.release();

        res.status(201).json({
            message: `Dados para a data ${dataDoRelatorio} foram sobrescritos com sucesso! ${values.length} novos registros inseridos.`
        });

    } catch (dbError) {
        await connection.rollback();
        connection.release();
        console.error('Erro na transação de upload para PCPRE027:', dbError);
        return res.status(500).json({ error: 'Erro ao salvar os dados no banco. A operação foi cancelada.', details: dbError.message });
    }
});

// Rota para fazer upload dos dados da planilha PCPMV096
app.post('/api/planejamento/upload-pcpmv096', authenticateToken, async (req, res) => {
    const data = req.body.data;

    if (!data || !Array.isArray(data) || data.length === 0) {
        return res.status(400).json({ error: 'Formato de dados inválido ou arquivo vazio.' });
    }

    const dataDoRelatorio = data[0].data;

    if (!dataDoRelatorio) {
        return res.status(400).json({ error: 'Não foi possível determinar a data do relatório a partir da planilha.' });
    }

    const connection = await db.promise().getConnection();

    try {
        await connection.beginTransaction();

        const formatarData = (dataInput) => {
            if (typeof dataInput !== 'string' || !dataInput) return null;
            const match = dataInput.match(/(\d{2})\/(\d{2})\/(\d{4})/);
            if (match) {
                const [_, dia, mes, ano] = match;
                let dataObj = new Date(ano, mes - 1, dia);
                const horaMatch = dataInput.match(/(\d{2}):(\d{2}):(\d{2})/);
                if (horaMatch) {
                    dataObj.setHours(horaMatch[1], horaMatch[2], horaMatch[3]);
                    if (dataObj.getHours() < 3) {
                        dataObj.setDate(dataObj.getDate() - 1);
                    }
                }
                const finalAno = dataObj.getFullYear();
                const finalMes = String(dataObj.getMonth() + 1).padStart(2, '0');
                const finalDia = String(dataObj.getDate()).padStart(2, '0');
                return `${finalAno}-${finalMes}-${finalDia}`;
            }
            return null;
        };

        const dataParaOperacao = formatarData(dataDoRelatorio);

        if (dataParaOperacao) {
            await connection.query('DELETE FROM PCPMV096 WHERE data = ?', [dataParaOperacao]);
        } else {
            throw new Error('Data para operação inválida.');
        }

        const colunasDoBanco = [
            'data', 'celula', 'turno', 'nome_processo', 'ordem', 'nome_celula',
            'nome_produto', 'marca', 'quantidade', 'documento_lote'
        ];
        const query = `INSERT INTO PCPMV096 (${colunasDoBanco.join(', ')}) VALUES ?`;

        const determinarMarca = (nomeProduto) => {
            if (typeof nomeProduto !== 'string') return null;
            const nomeLower = nomeProduto.toLowerCase();
            if (nomeLower.includes('asics')) return 'ASICS';
            if (nomeLower.includes('fila')) return 'FILA';
            if (nomeLower.includes('umbro')) return 'UMBRO';
            return null;
        };

        // <<< ALTERAÇÃO APLICADA AQUI: Agregação por "Nome da célula" e "Nome do produto" >>>
        const dadosAgregados = new Map();
        for (const row of data) {
            // Cria uma chave única combinando o nome da célula e o nome do produto
            const chaveUnica = `${row.nome_celula}|${row.nome_produto}`;

            // Pula a linha se um dos componentes da chave estiver faltando
            if (!row.nome_celula || !row.nome_produto) continue;

            const quantidade = parseInt(row.quantidade) || 0;

            if (dadosAgregados.has(chaveUnica)) {
                // Se a combinação já existe no mapa, apenas soma a quantidade
                dadosAgregados.get(chaveUnica).quantidade += quantidade;
            } else {
                // Se for a primeira vez que essa combinação aparece, adiciona a linha inteira ao mapa
                row.quantidade = quantidade;
                dadosAgregados.set(chaveUnica, row);
            }
        }
        const dadosFinais = Array.from(dadosAgregados.values());
        // <<< FIM DA ALTERAÇÃO >>>

        const values = dadosFinais.map(row => {
            const marcaProduto = determinarMarca(row.nome_produto);
            let turnoFormatado = row.turno;
            if (turnoFormatado && typeof turnoFormatado === 'string') {
                turnoFormatado = turnoFormatado.replace(/Turno /i, '').trim();
            }

            return [
                dataParaOperacao,
                row.celula,
                turnoFormatado,
                row.nome_processo,
                row.ordem,
                row.nome_celula,
                row.nome_produto,
                marcaProduto,
                row.quantidade, // Esta é a quantidade já somada para o grupo
                row.documento_lote
            ];
        });

        if (values.length > 0) {
            await connection.query(query, [values]);
        }

        await connection.commit();
        res.status(201).json({
            message: `Dados para a data ${dataDoRelatorio.split(' ')[0]} foram sobrescritos com sucesso! ${values.length} registros consolidados inseridos.`
        });

    } catch (dbError) {
        await connection.rollback();
        console.error('Erro na transação de upload para PCPMV096:', dbError);
        return res.status(500).json({ error: 'Erro ao salvar os dados no banco. A operação foi cancelada.', details: dbError.message });
    } finally {
        connection.release();
    }
});

/*---------------------------------------------------------------Rotas Melhoria */'checklist_melhoria_page.dart'/*------------------------------------------------------------------*/

/* ---------------------------------------------------------- Rotas Melhoria Contínua*/'Checklist' /*-------------------------------------------------------------------*/

app.get('/api/melhoria/checklist/fields', (req, res) => {
    const { checklist_id } = req.query;

    if (!checklist_id) {
        // Se nenhum ID for fornecido, retorna uma lista vazia para evitar erros no app.
        return res.status(200).json([]);
    }

    // A query SQL foi corrigida para usar a coluna 'checklist_id'
    const query = 'SELECT id, nome_campo FROM melhoria_checklist_lista_tp WHERE ativo = 1 AND checklist_id = ? ORDER BY nome_campo ASC';

    db.query(query, [checklist_id], (err, results) => {
        if (err) {
            console.error('Erro ao buscar campos do checklist:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }

        // Retorna apenas os campos {id, nome_campo} como antes
        const finalResults = results.map(r => ({ id: r.id, nome_campo: r.nome_campo }));
        res.status(200).json(finalResults);
    });
});

// ROTA CORRIGIDA para buscar TODAS as perguntas de um checklist (usada na tela de configuração)
app.get('/api/melhoria/checklist/fields/all', (req, res) => {
    const { checklist_id } = req.query;
    if (!checklist_id) {
        return res.status(400).json({ error: 'Parâmetro "checklist_id" é obrigatório.' });
    }
    const query = 'SELECT id, nome_campo, ativo FROM melhoria_checklist_lista_tp WHERE checklist_id = ? ORDER BY nome_campo ASC';
    db.query(query, [checklist_id], (err, results) => {
        if (err) {
            console.error('Erro ao buscar todas as perguntas do checklist:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        const finalResults = results.map(field => ({
            ...field,
            ativo: Boolean(field.ativo)
        }));
        res.status(200).json(finalResults);
    });
});

// Rota para ATIVAR/DESATIVAR um campo do checklist
app.put('/api/melhoria/checklist/fields/:id/toggle', (req, res) => {
    const { id } = req.params;
    const { ativo } = req.body;

    if (ativo === undefined || typeof ativo !== 'boolean') {
        return res.status(400).json({ error: "O corpo da requisição deve conter um campo 'ativo' booleano." });
    }

    const ativoDbValue = ativo ? 1 : 0;

    const query = 'UPDATE melhoria_checklist_lista_tp SET ativo = ? WHERE id = ?';
    db.query(query, [ativoDbValue, id], (err, result) => {
        if (err) {
            console.error('Erro ao atualizar o status do campo:', err);
            return res.status(500).json({ error: 'Erro ao atualizar o status do campo.' });
        }
        if (result.affectedRows === 0) {
            return res.status(404).json({ error: 'Campo não encontrado.' });
        }
        res.status(200).json({ message: 'Status do campo atualizado com sucesso!' });
    });
});

// ROTA CORRIGIDA para adicionar uma nova pergunta a um checklist específico
app.post('/api/melhoria/checklist/fields', (req, res) => {
    const { nome_campo, checklist_id } = req.body;
    if (!nome_campo || !checklist_id) {
        return res.status(400).json({ error: 'O nome da pergunta e o ID do checklist são obrigatórios.' });
    }
    const query = 'INSERT INTO melhoria_checklist_lista_tp (nome_campo, checklist_id) VALUES (?, ?)';
    db.query(query, [nome_campo, checklist_id], (err, result) => {
        if (err) {
            if (err.code === 'ER_DUP_ENTRY') {
                return res.status(409).json({ error: 'Esta pergunta já existe para este checklist.' });
            }
            console.error('Erro ao adicionar nova pergunta:', err);
            return res.status(500).json({ error: 'Erro ao salvar a pergunta.' });
        }
        res.status(201).json({ message: 'Pergunta adicionada com sucesso!', id: result.insertId });
    });
});
// Rota para remover (excluir permanentemente) um campo do checklist de melhoria
app.delete('/api/melhoria/checklist/fields/:id', (req, res) => {
    const { id } = req.params;
    const query = 'DELETE FROM melhoria_checklist_lista_tp WHERE id = ?';
    db.query(query, [id], (err, result) => {
        if (err) {
            console.error('Erro ao remover campo:', err);
            return res.status(500).json({ error: 'Erro ao remover o campo.' });
        }
        if (result.affectedRows === 0) {
            return res.status(404).json({ error: 'Campo não encontrado.' });
        }
        res.status(200).json({ message: 'Campo removido com sucesso!' });
    });
});

// Rota para salvar um registro de checklist do modal
app.post('/api/melhoria/checklist/save', (req, res) => {
    const {
        data_checklist, numero_maquina, modelo, numero_serie,
        observacoes, marca, predio, turno, setor, celula,
        checklist_data, registrado_por,
        nome_usuario, cod_cracha, cod_barra, checklist_setor, operacao,
        data_hora_confirmacao
    } = req.body;

    if (!data_checklist || !checklist_data) {
        return res.status(400).json({ error: 'Data e itens do checklist são obrigatórios.' });
    }

    // A LÓGICA DE CÁLCULO FOI MOVIDA PARA O BACKEND
    let total_conforme = 0;
    let total_nao_conforme = 0;
    let total_nao_se_aplica = 0;
    for (const status of Object.values(checklist_data)) {
        if (status === 'Conforme') total_conforme++;
        else if (status === 'NaoConforme') total_nao_conforme++;
        else if (status === 'NaoSeAplica') total_nao_se_aplica++;
    }
    const total_itens_avaliados = total_conforme + total_nao_conforme;
    let percentual_conformidade = 0.00;
    if (total_itens_avaliados > 0) {
        percentual_conformidade = (total_conforme / total_itens_avaliados) * 100;
    }

    const [dia, mes, ano] = data_checklist.split('/');
    const dataSQL = `${ano}-${mes}-${dia}`;
    const checklistJsonString = JSON.stringify(checklist_data);

    const query = `
        INSERT INTO melhoria_checklist_db (
            data_checklist, numero_maquina, modelo, numero_serie, observacoes, 
            marca, predio, turno, setor, celula, nome_usuario,
            checklist_data, total_conforme, total_nao_conforme, total_nao_se_aplica, 
            total_itens_avaliados, percentual_conformidade, registrado_por,
            cod_cracha, cod_barra, checklist_setor, operacao,
            data_hora_confirmacao 
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    `;
    const values = [
        dataSQL, numero_maquina, modelo, numero_serie, observacoes,
        marca, predio, turno, setor, celula, nome_usuario,
        checklistJsonString, total_conforme, total_nao_conforme, total_nao_se_aplica,
        total_itens_avaliados, percentual_conformidade.toFixed(2), registrado_por,
        cod_cracha, cod_barra, checklist_setor, operacao,
        data_hora_confirmacao
    ];

    db.query(query, values, (err, result) => {
        if (err) {
            console.error('Erro ao salvar checklist no banco de dados:', err);
            return res.status(500).json({ error: 'Erro interno ao salvar checklist.' });
        }
        res.status(201).json({ message: 'Checklist registrado com sucesso!', id: result.insertId });
    });
});

// Rota para ATUALIZAR (EDITAR) um registro de checklist existente
app.put('/api/melhoria/checklist/registros/:id', (req, res) => {
    const { id } = req.params;
    const {
        data_checklist, numero_maquina, modelo, numero_serie, observacoes,
        marca, predio, turno, setor, celula,
        checklist_data, registrado_por
    } = req.body;

    let total_conforme = 0;
    let total_nao_conforme = 0;
    let total_nao_se_aplica = 0;
    for (const status of Object.values(checklist_data)) {
        if (status === 'Conforme') total_conforme++;
        else if (status === 'NaoConforme') total_nao_conforme++;
        else if (status === 'NaoSeAplica') total_nao_se_aplica++;
    }
    const total_itens_avaliados = total_conforme + total_nao_conforme;
    let percentual_conformidade = 0.00;
    if (total_itens_avaliados > 0) {
        percentual_conformidade = (total_conforme / total_itens_avaliados) * 100;
    }

    const [dia, mes, ano] = data_checklist.split('/');
    const dataSQL = `${ano}-${mes}-${dia}`;
    const checklistJsonString = JSON.stringify(checklist_data);

    const query = `
        UPDATE melhoria_checklist_db SET
            data_checklist = ?, numero_maquina = ?, modelo = ?, numero_serie = ?,
            observacoes = ?, marca = ?, predio = ?, turno = ?, setor = ?, celula = ?,
            checklist_data = ?, total_conforme = ?, total_nao_conforme = ?,
            total_nao_se_aplica = ?, total_itens_avaliados = ?, percentual_conformidade = ?,
            registrado_por = ?
        WHERE id = ?
    `;
    const values = [
        dataSQL, numero_maquina, modelo, numero_serie, observacoes,
        marca, predio, turno, setor, celula,
        checklistJsonString, total_conforme, total_nao_conforme, total_nao_se_aplica,
        total_itens_avaliados, percentual_conformidade.toFixed(2), registrado_por, id
    ];

    db.query(query, values, (err, result) => {
        if (err) {
            console.error('Erro ao atualizar checklist no banco de dados:', err);
            return res.status(500).json({ error: 'Erro interno ao atualizar checklist.' });
        }
        if (result.affectedRows === 0) {
            return res.status(404).json({ error: 'Registro não encontrado para atualização.' });
        }
        res.status(200).json({ message: 'Checklist atualizado com sucesso!' });
    });
});

// Rota para EXCLUIR um registro de checklist
app.delete('/api/melhoria/checklist/registros/:id', (req, res) => {
    const { id } = req.params;
    const query = 'DELETE FROM melhoria_checklist_db WHERE id = ?';
    db.query(query, [id], (err, result) => {
        if (err) {
            console.error('Erro ao excluir checklist:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        if (result.affectedRows === 0) {
            return res.status(404).json({ error: 'Registro não encontrado para exclusão.' });
        }
        res.status(200).json({ message: 'Registro de checklist excluído com sucesso!' });
    });
});

// Rota para buscar os registros de checklist com filtros
app.get('/api/melhoria/checklist/registros', async (req, res) => {
    try {
        const { marca, setor, predio, celula, turno, data_checklist, operacao } = req.query;

        let sql = `
            SELECT 
                id,
                data_checklist, 
                numero_maquina,
                modelo,
                numero_serie,
                observacoes,
                marca,
                predio,
                turno,
                setor,
                celula,
                nome_usuario,
                checklist_data,
                total_conforme,
                total_nao_conforme,
                total_nao_se_aplica,
                total_itens_avaliados,
                percentual_conformidade,
                registrado_por,
                cod_cracha,
                checklist_setor,
                operacao
            FROM melhoria_checklist_db
            WHERE 1=1
        `;

        const params = [];

        if (marca && marca !== 'Todos') {
            sql += ' AND marca = ?';
            params.push(marca);
        }

        if (setor && setor !== 'Todos') {
            sql += ' AND checklist_setor = ?';
            params.push(setor);
        }

        if (predio && predio !== 'Todos') {
            sql += ' AND predio = ?';
            params.push(predio);
        }

        if (celula && celula !== 'Todos') {
            sql += ' AND celula = ?';
            params.push(celula);
        }

        if (turno && turno !== 'Todos') {
            sql += ' AND turno = ?';
            params.push(turno);
        }

        if (data_checklist) {
            sql += ' AND DATE(data_checklist) = ?';
            params.push(data_checklist);
        }

        // NOVO: Adiciona a condição para o filtro de 'operacao'
        if (operacao && operacao !== 'Todos') {
            sql += ' AND operacao = ?';
            params.push(operacao);
        }

        sql += ' ORDER BY data_checklist DESC';

        console.log('SQL Query:', sql);
        console.log('Parameters:', params);

        const [rows] = await db.promise().query(sql, params);
        res.json(rows);

    } catch (err) {
        console.error('Erro ao buscar registros de checklist:', err);
        res.status(500).json({ error: 'Erro interno do servidor', details: err.message });
    }
});

// Rota para buscar Setores (agora é o filtro principal, independente)
app.get('/api/melhoria/filtros/setores', (req, res) => {
    const query = "SELECT DISTINCT processo as value FROM PCPCA162 WHERE processo IS NOT NULL AND processo <> '' ORDER BY processo";
    db.query(query, (err, results) => {
        if (err) return res.status(500).json({ error: 'Erro ao buscar setores.' });
        res.status(200).json(results.map(r => r.value));
    });
});

// Rota para buscar Prédios COM BASE no Setor selecionado
app.get('/api/melhoria/filtros/predios', (req, res) => {
    const { setor } = req.query;
    if (!setor) {
        return res.status(400).json({ error: 'Parâmetro "setor" é obrigatório.' });
    }
    const query = "SELECT DISTINCT predio AS value FROM PCPCA162 WHERE processo = ? AND predio IS NOT NULL AND TRIM(predio) <> '' ORDER BY value";
    db.query(query, [setor], (err, results) => {
        if (err) return res.status(500).json({ error: 'Erro ao buscar prédios.' });
        res.status(200).json(results.map(r => r.value));
    });
});

// Rota para buscar Células COM BASE no Setor e Prédio selecionados
app.get('/api/melhoria/filtros/celulas', (req, res) => {
    const { setor, predio } = req.query;
    if (!setor || !predio) {
        return res.status(400).json({ error: 'Parâmetros "setor" e "predio" são obrigatórios.' });
    }
    const query = "SELECT DISTINCT nome_celula AS value FROM PCPCA162 WHERE processo = ? AND predio = ? AND nome_celula IS NOT NULL AND nome_celula <> '' ORDER BY nome_celula";
    db.query(query, [setor, predio], (err, results) => {
        if (err) {
            console.error("Erro ao buscar células:", err);
            return res.status(500).json({ error: 'Erro ao buscar células.' });
        }
        res.status(200).json(results.map(r => r.value));
    });
});

// Rota para buscar Turnos COM BASE na Célula selecionada
app.get('/api/melhoria/filtros/turnos', (req, res) => {
    const { celula } = req.query;
    if (!celula) {
        return res.status(400).json({ error: 'Parâmetro "celula" é obrigatório.' });
    }
    const query = "SELECT DISTINCT nome_turno AS value FROM PCPCA162 WHERE nome_celula = ? AND nome_turno IS NOT NULL AND nome_turno <> '' ORDER BY nome_turno";
    db.query(query, [celula], (err, results) => {
        if (err) {
            console.error("Erro ao buscar turnos:", err);
            return res.status(500).json({ error: 'Erro ao buscar turnos.' });
        }
        res.status(200).json(results.map(r => r.value));
    });
});

// Rota para buscar a lista de setores disponíveis
app.get('/api/melhoria/config/setores', (req, res) => {
    const query = "SELECT DISTINCT processo as nome_setor FROM PCPCA162 WHERE processo IS NOT NULL AND processo <> '' ORDER BY processo";
    db.query(query, (err, results) => {
        if (err) {
            console.error("Erro ao buscar setores:", err);
            return res.status(500).json({ error: 'Erro ao buscar setores.' });
        }
        res.status(200).json(results.map(r => r.nome_setor));
    });
});

// Rota para Marcas (continua independente)
app.get('/api/melhoria/filtros/marcas', (req, res) => {
    const query = "SELECT DISTINCT marca AS value FROM melhoria_checklist_db WHERE marca IS NOT NULL AND marca <> '' ORDER BY marca";
    db.query(query, (err, results) => {
        if (err) {
            console.error("Erro ao buscar marcas:", err);
            return res.status(500).json({ error: 'Erro ao buscar marcas.' });
        }
        res.status(200).json(results.map(r => r.value));
    });
});

// Rota para buscar todos os números de máquinas únicos do checklist de melhoria
app.get('/api/melhoria/checklist/maquinas', (req, res) => {
    const query = "SELECT DISTINCT numero_maquina FROM melhoria_checklist_db WHERE numero_maquina IS NOT NULL AND numero_maquina != '' ORDER BY numero_maquina ASC";
    db.query(query, (err, results) => {
        if (err) {
            console.error("Erro ao buscar números de máquina:", err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        const maquinas = results.map(r => r.numero_maquina);
        res.status(200).json(maquinas);
    });
});

/* ---------------------------------------------------------- Rotas Melhoria Contínua*/'Colaboradores sem Treinamento' /*-------------------------------------------------------------------*/

// Rotas Melhoria Contínua 'Colaboradores sem Treinamento'
app.post('/api/melhoria/colaboradores', async (req, res) => {
    const { cracha, colaborador, nome_do_processo, predio, nome_da_celula, turno, operacao, marca } = req.body; // Adicionado 'marca'

    if (!cracha || !colaborador || !nome_do_processo || !operacao || !marca) { // 'marca' adicionada à validação
        return res.status(400).json({ error: 'Código do crachá, nome, setor, operação e marca são obrigatórios.' });
    }

    try {
        // Verifica se a combinação de crachá, nome_do_processo e operacao já existe
        const [existing] = await db.promise().query(
            'SELECT cracha FROM melhoria_treinamentos_db WHERE cracha = ? AND nome_do_processo = ? AND operacao = ?',
            [cracha, nome_do_processo, operacao]
        );

        if (existing.length > 0) {
            return res.status(409).json({ error: 'Colaborador já tem cadastro para esta operação e setor.' });
        }

        const query = `
            INSERT INTO melhoria_treinamentos_db (
                cracha, colaborador, nome_do_processo, predio, nome_da_celula, turno, operacao, marca, data_cadastro
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
        `;

        await db.promise().query(query, [
            cracha, colaborador, nome_do_processo, predio, nome_da_celula, turno, operacao, marca, new Date()
        ]);

        res.status(201).json({ message: 'Colaborador cadastrado com sucesso!' });
    } catch (err) {
        console.error('Erro ao cadastrar colaborador:', err);
        return res.status(500).json({ error: 'Erro interno do servidor.' });
    }
});
/* ---------------------------------------------------------- Rotas Melhoria Contínua*/'Cadastro de Máquinas' /*-------------------------------------------------------------------*/

// GET: Rota para buscar a lista completa de máquinas cadastradas
app.get('/api/melhoria/maquinas', (req, res) => {
    const query = "SELECT id, numero_maquina FROM melhoria_maquinas_tp ORDER BY numero_maquina ASC";
    db.query(query, (err, results) => {
        if (err) {
            console.error("Erro ao buscar máquinas:", err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        res.status(200).json(results);
    });
});

// POST: Rota para adicionar uma nova máquina
app.post('/api/melhoria/maquinas', (req, res) => {
    const { numero_maquina } = req.body;
    if (!numero_maquina || numero_maquina.trim() === '') {
        return res.status(400).json({ error: 'O número da máquina é obrigatório.' });
    }
    const query = "INSERT INTO melhoria_maquinas_tp (numero_maquina) VALUES (?)";
    db.query(query, [numero_maquina.trim()], (err, result) => {
        if (err) {
            if (err.code === 'ER_DUP_ENTRY') {
                return res.status(409).json({ error: 'Este número de máquina já está cadastrado.' });
            }
            console.error("Erro ao adicionar máquina:", err);
            return res.status(500).json({ error: 'Erro ao salvar no banco de dados.' });
        }
        res.status(201).json({ message: 'Máquina cadastrada com sucesso!', id: result.insertId });
    });
});

// PUT: Rota para editar uma máquina existente
app.put('/api/melhoria/maquinas/:id', (req, res) => {
    const { id } = req.params;
    const { numero_maquina } = req.body;
    if (!numero_maquina || numero_maquina.trim() === '') {
        return res.status(400).json({ error: 'O número da máquina é obrigatório.' });
    }
    const query = "UPDATE melhoria_maquinas_tp SET numero_maquina = ? WHERE id = ?";
    db.query(query, [numero_maquina.trim(), id], (err, result) => {
        if (err) {
            if (err.code === 'ER_DUP_ENTRY') {
                return res.status(409).json({ error: 'Este número de máquina já está em uso.' });
            }
            console.error("Erro ao atualizar máquina:", err);
            return res.status(500).json({ error: 'Erro ao atualizar no banco de dados.' });
        }
        if (result.affectedRows === 0) {
            return res.status(404).json({ error: 'Máquina não encontrada.' });
        }
        res.status(200).json({ message: 'Máquina atualizada com sucesso!' });
    });
});

// DELETE: Rota para remover uma máquina
app.delete('/api/melhoria/maquinas/:id', (req, res) => {
    const { id } = req.params;
    const query = "DELETE FROM melhoria_maquinas_tp WHERE id = ?";
    db.query(query, [id], (err, result) => {
        if (err) {
            console.error("Erro ao deletar máquina:", err);
            return res.status(500).json({ error: 'Erro ao deletar no banco de dados.' });
        }
        if (result.affectedRows === 0) {
            return res.status(404).json({ error: 'Máquina não encontrada.' });
        }
        res.status(200).json({ message: 'Máquina removida com sucesso!' });
    });
});

/* ---------------------------------------------------------- Rotas Melhoria Contínua*/'Cadastro de Usuários' /*-------------------------------------------------------------------*/


// POST: Rota para adicionar um novo usuário da melhoria
app.post('/api/melhoria/usuarios', (req, res) => {
    const { nome, cod_cracha } = req.body;
    if (!nome || !cod_cracha) {
        return res.status(400).json({ error: 'Nome e código do crachá são obrigatórios.' });
    }
    const query = "INSERT INTO melhoria_usuarios_tp (nome, cod_cracha) VALUES (?, ?)";
    db.query(query, [nome, cod_cracha], (err, result) => {
        if (err) {
            if (err.code === 'ER_DUP_ENTRY') {
                return res.status(409).json({ error: 'Este código de crachá já está cadastrado.' });
            }
            return res.status(500).json({ error: 'Erro ao salvar no banco de dados.' });
        }
        res.status(201).json({ message: 'Usuário cadastrado com sucesso!', id: result.insertId });
    });
});

// PUT: Rota para editar um usuário da melhoria
app.put('/api/melhoria/usuarios/:id', (req, res) => {
    const { id } = req.params;
    const { nome, cod_cracha } = req.body;
    if (!nome || !cod_cracha) {
        return res.status(400).json({ error: 'Nome e código do crachá são obrigatórios.' });
    }
    const query = "UPDATE melhoria_usuarios_tp SET nome = ?, cod_cracha = ? WHERE id = ?";
    db.query(query, [nome, cod_cracha, id], (err, result) => {
        if (err) {
            if (err.code === 'ER_DUP_ENTRY') {
                return res.status(409).json({ error: 'Este código de crachá já está em uso.' });
            }
            return res.status(500).json({ error: 'Erro ao atualizar no banco de dados.' });
        }
        if (result.affectedRows === 0) {
            return res.status(404).json({ error: 'Usuário não encontrado.' });
        }
        res.status(200).json({ message: 'Usuário atualizado com sucesso!' });
    });
});

// DELETE: Rota para remover um usuário da melhoria
app.delete('/api/melhoria/usuarios/:id', (req, res) => {
    const { id } = req.params;
    const query = "DELETE FROM melhoria_usuarios_tp WHERE id = ?";
    db.query(query, [id], (err, result) => {
        if (err) {
            return res.status(500).json({ error: 'Erro ao deletar no banco de dados.' });
        }
        if (result.affectedRows === 0) {
            return res.status(404).json({ error: 'Usuário não encontrado.' });
        }
        res.status(200).json({ message: 'Usuário removido com sucesso!' });
    });
});

// POST: Rota para adicionar um novo usuário da melhoria
app.post('/api/melhoria/usuarios', (req, res) => {
    const { nome, cod_cracha } = req.body;
    if (!nome || !cod_cracha) {
        return res.status(400).json({ error: 'Nome e código do crachá são obrigatórios.' });
    }
    const query = "INSERT INTO melhoria_usuarios_tp (nome, cod_cracha) VALUES (?, ?)";
    db.query(query, [nome, cod_cracha], (err, result) => {
        if (err) {
            if (err.code === 'ER_DUP_ENTRY') {
                return res.status(409).json({ error: 'Este código de crachá já está cadastrado.' });
            }
            return res.status(500).json({ error: 'Erro ao salvar no banco de dados.' });
        }
        res.status(201).json({ message: 'Usuário cadastrado com sucesso!', id: result.insertId });
    });
});

// PUT: Rota para editar um usuário da melhoria
app.put('/api/melhoria/usuarios/:id', (req, res) => {
    const { id } = req.params;
    const { nome, cod_cracha } = req.body;
    if (!nome || !cod_cracha) {
        return res.status(400).json({ error: 'Nome e código do crachá são obrigatórios.' });
    }
    const query = "UPDATE melhoria_usuarios_tp SET nome = ?, cod_cracha = ? WHERE id = ?";
    db.query(query, [nome, cod_cracha, id], (err, result) => {
        if (err) {
            if (err.code === 'ER_DUP_ENTRY') {
                return res.status(409).json({ error: 'Este código de crachá já está em uso.' });
            }
            return res.status(500).json({ error: 'Erro ao atualizar no banco de dados.' });
        }
        if (result.affectedRows === 0) {
            return res.status(404).json({ error: 'Usuário não encontrado.' });
        }
        res.status(200).json({ message: 'Usuário atualizado com sucesso!' });
    });
});

// DELETE: Rota para remover um usuário da melhoria
app.delete('/api/melhoria/usuarios/:id', (req, res) => {
    const { id } = req.params;
    const query = "DELETE FROM melhoria_usuarios_tp WHERE id = ?";
    db.query(query, [id], (err, result) => {
        if (err) {
            return res.status(500).json({ error: 'Erro ao deletar no banco de dados.' });
        }
        if (result.affectedRows === 0) {
            return res.status(404).json({ error: 'Usuário não encontrado.' });
        }
        res.status(200).json({ message: 'Usuário removido com sucesso!' });
    });
});

// Rota para fazer upload da planilha de Treinamentos
app.post('/api/melhoria/treinamento/upload', authenticateToken, upload.single('file'), async (req, res) => {
    if (!req.file) {
        return res.status(400).json({ error: 'Nenhum arquivo foi enviado.' });
    }

    const fileBuffer = req.file.buffer;
    let dataRows = [];

    const columnIndices = {
        'turno': 0,
        'predio': 1,
        'cracha': 2,
        'nome_do_processo': 3,
        'celula': 4,
        'colaborador': 5,
        'tipo_de_avaliacao': 6,
        'nome_da_celula': 7,
        'operacao': 8,
        'nome_da_operacao': 9,
        'dificuldade': 10,
        'data_inicio': 11,
        'data_fim': 12,
        'status': 13,
        'registro': 14,
        'pre_requisitos': 15,
        'monitor': 16
    };

    try {
        const workbook = xlsx.read(fileBuffer, { type: 'buffer' });
        const sheetName = 'Dados';
        if (!workbook.Sheets[sheetName]) {
            return res.status(400).json({ error: `A aba '${sheetName}' não foi encontrada na planilha.` });
        }
        const worksheet = workbook.Sheets[sheetName];

        const sheetData = xlsx.utils.sheet_to_json(worksheet, { header: 1 });

        let headerRowIndex = -1;
        if (sheetData.length > 0 && sheetData[0][0]?.toString().trim().toLowerCase() === 'turno') {
            headerRowIndex = 0;
        }

        if (headerRowIndex === -1) {
            return res.status(400).json({ error: "Não foi possível encontrar a linha de cabeçalho 'Turno'." });
        }

        dataRows = sheetData.slice(headerRowIndex + 1);

    } catch (e) {
        console.error('Erro ao processar o arquivo:', e);
        return res.status(500).json({ error: `Erro ao processar o arquivo: ${e.message}` });
    }

    const connection = await db.promise().getConnection();

    try {
        await connection.beginTransaction();

        // <<< ALTERAÇÃO: Deleta todos os registros existentes antes de inserir novos >>>
        await connection.query('DELETE FROM melhoria_treinamentos_list');

        const dbColumns = [
            'turno', 'predio', 'cracha', 'nome_do_processo', 'celula', 'colaborador',
            'tipo_de_avaliacao', 'nome_da_celula', 'operacao', 'nome_da_operacao',
            'dificuldade', 'data_inicio', 'data_fim', 'status', 'registro',
            'pre_requisitos', 'monitor'
        ];

        const query = `INSERT INTO melhoria_treinamentos_list (${dbColumns.join(', ')}) VALUES ?`;

        const values = dataRows.map(row => {
            const dataInicio = parseExcelDate(row[columnIndices.data_inicio]);
            const dataFim = parseExcelDate(row[columnIndices.data_fim]);

            return [
                row[columnIndices.turno],
                row[columnIndices.predio],
                row[columnIndices.cracha],
                row[columnIndices.nome_do_processo],
                row[columnIndices.celula],
                row[columnIndices.colaborador],
                row[columnIndices.tipo_de_avaliacao],
                row[columnIndices.nome_da_celula],
                row[columnIndices.operacao],
                row[columnIndices.nome_da_operacao],
                row[columnIndices.dificuldade],
                dataInicio,
                dataFim,
                row[columnIndices.status],
                row[columnIndices.registro],
                row[columnIndices.pre_requisitos],
                row[columnIndices.monitor],
            ];
        }).filter(row => row[columnIndices.cracha] !== null && String(row[columnIndices.cracha]).trim() !== '');

        if (values.length > 0) {
            await connection.query(query, [values]);
        }

        await connection.commit();
        connection.release();

        res.status(201).json({
            message: `Dados da planilha de treinamentos substituídos com sucesso! ${values.length} registros foram inseridos.`
        });
    } catch (dbError) {
        await connection.rollback();
        connection.release();
        console.error('Erro na transação ao substituir dados:', dbError);
        return res.status(500).json({ error: 'Erro ao salvar os dados no banco. A operação foi cancelada.', details: dbError.message });
    }
});
/* ---------------------------------------------------------- Rotas Melhoria Contínua*/'Gerenciamento de Checklists' /*-------------------------------------------------------------------*/
// GET: Rota para buscar todos os checklists de um setor específico
app.get('/api/melhoria/checklists', (req, res) => {
    const { nome_checklist, setor } = req.query; // Adicionado nome_checklist ao req.query
    if (!setor) {
        return res.status(400).json({ error: 'O parâmetro setor é obrigatório.' });
    }

    let query = "SELECT id, nome_checklist, nome_setor, ativo FROM melhoria_checklists_tp WHERE nome_setor = ? AND ativo = 1";
    const params = [setor];

    if (nome_checklist) {
        query += " AND nome_checklist = ?";
        params.push(nome_checklist);
    }

    query += " ORDER BY nome_checklist ASC";

    db.query(query, params, (err, results) => {
        if (err) {
            console.error("Erro ao buscar checklists:", err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        const finalResults = results.map(c => ({ ...c, ativo: Boolean(c.ativo) }));
        res.status(200).json(finalResults);
    });
});

// POST: Rota para adicionar um novo checklist
app.post('/api/melhoria/checklists', (req, res) => {
    const { nome_checklist, nome_setor } = req.body;
    if (!nome_checklist || !nome_setor) {
        return res.status(400).json({ error: 'O nome do checklist e o setor são obrigatórios.' });
    }
    const query = "INSERT INTO melhoria_checklists_tp (nome_checklist, nome_setor) VALUES (?, ?)";
    db.query(query, [nome_checklist, nome_setor], (err, result) => {
        if (err) {
            console.error("Erro ao adicionar checklist:", err);
            return res.status(500).json({ error: 'Erro ao salvar no banco de dados.' });
        }
        res.status(201).json({ message: 'Checklist cadastrado com sucesso!', id: result.insertId });
    });
});

// PUT: Rota para editar um checklist existente
app.put('/api/melhoria/checklists/:id', (req, res) => {
    const { id } = req.params;
    const { nome_checklist, ativo } = req.body;

    if (!nome_checklist || ativo === undefined) {
        return res.status(400).json({ error: 'O nome do checklist e o status de ativo são obrigatórios.' });
    }
    const query = "UPDATE melhoria_checklists_tp SET nome_checklist = ?, ativo = ? WHERE id = ?";
    db.query(query, [nome_checklist, ativo, id], (err, result) => {
        if (err) {
            console.error("Erro ao atualizar checklist:", err);
            return res.status(500).json({ error: 'Erro ao atualizar no banco de dados.' });
        }
        if (result.affectedRows === 0) {
            return res.status(404).json({ error: 'Checklist não encontrado.' });
        }
        res.status(200).json({ message: 'Checklist atualizado com sucesso!' });
    });
});

// DELETE: Rota para remover um checklist (e suas perguntas, devido ao ON DELETE CASCADE)
app.delete('/api/melhoria/checklists/:id', (req, res) => {
    const { id } = req.params;
    const query = "DELETE FROM melhoria_checklists_tp WHERE id = ?";
    db.query(query, [id], (err, result) => {
        if (err) {
            console.error("Erro ao deletar checklist:", err);
            return res.status(500).json({ error: 'Erro ao deletar no banco de dados.' });
        }
        if (result.affectedRows === 0) {
            return res.status(404).json({ error: 'Checklist não encontrado.' });
        }
        res.status(200).json({ message: 'Checklist e suas perguntas foram removidos com sucesso!' });
    });
});
// Rota para buscar colaborador na tabela melhoria_treinamentos_list
app.get('/api/melhoria/treinamentos/cracha/:cracha', async (req, res) => {
    const { cracha } = req.params;

    if (!cracha) {
        return res.status(400).json({ error: 'O código do crachá é obrigatório.' });
    }

    const query = `
        SELECT 
            colaborador, 
            nome_do_processo, 
            predio, 
            nome_da_celula, 
            turno
        FROM melhoria_treinamentos_list
        WHERE cracha = ?
        LIMIT 1
    `;

    try {
        const [results] = await db.promise().query(query, [cracha]);

        if (results.length > 0) {
            res.status(200).json({
                colaborador: results[0].colaborador,
                nome_do_processo: results[0].nome_do_processo,
                predio: results[0].predio,
                nome_da_celula: results[0].nome_da_celula,
                turno: results[0].turno,
            });
        } else {
            // Removida a linha que retornava 404.
            // Agora retorna 200, mas com um objeto vazio.
            res.status(200).json({});
        }
    } catch (err) {
        console.error('Erro ao buscar colaborador por crachá:', err);
        return res.status(500).json({ error: 'Erro interno do servidor.' });
    }
});
// Rota para buscar operações com base no setor
app.get('/api/melhoria/operacoes/:processo', authenticateToken, async (req, res) => {
    const { processo } = req.params;
    if (!processo) {
        return res.status(400).json({ error: 'O parâmetro processo é obrigatório.' });
    }
    const query = 'SELECT nome_da_operacao FROM melhoria_operacoes_list WHERE nome_do_processo = ?';
    try {
        const [results] = await db.promise().query(query, [processo]);
        const operacoes = results.map(r => r.nome_da_operacao);
        res.status(200).json(operacoes);
    } catch (err) {
        console.error('Erro ao buscar operações:', err);
        return res.status(500).json({ error: 'Erro interno do servidor.' });
    }
});

// ROTA PARA BUSCAR DADOS CONSOLIDADOS DE ACURACIDADE DE TREINAMENTO COM FILTROS
app.get('/api/melhoria/acuracidade/consolidado', async (req, res) => {
    const { mesAno, marca, turno } = req.query;

    if (!mesAno) {
        return res.status(400).json({ error: 'O parâmetro mesAno é obrigatório.' });
    }

    const [ano, mes] = mesAno.split('-');

    try {
        const connection = await db.promise().getConnection();

        // Construção da cláusula WHERE dinamicamente para os checklists
        let checklistWhereClause = 'WHERE 1=1';
        const checklistParams = [];

        if (mesAno) {
            checklistWhereClause += ' AND YEAR(data_checklist) = ? AND MONTH(data_checklist) = ?';
            checklistParams.push(ano, mes);
        }
        if (marca && marca !== 'Todos') {
            checklistWhereClause += ' AND marca = ?';
            checklistParams.push(marca);
        }
        if (turno && turno !== 'Todos') {
            checklistWhereClause += ' AND turno = ?';
            checklistParams.push(turno);
        }

        // Query 1: Contagem de checklists por setor e operação
        const [checklistsCount] = await connection.query(`
            SELECT 
                checklist_setor,
                COALESCE(operacao, 'N/A') as operacao,
                COUNT(*) as total_checklists
            FROM melhoria_checklist_db
            ${checklistWhereClause}
            GROUP BY checklist_setor, operacao
        `, checklistParams);

        // Construção da cláusula WHERE dinamicamente para os sem treinamento
        let treinamentoWhereClause = 'WHERE nome_do_processo IS NOT NULL';
        const treinamentoParams = [];

        if (marca && marca !== 'Todos') {
            treinamentoWhereClause += ' AND marca = ?';
            treinamentoParams.push(marca);
        }
        if (turno && turno !== 'Todos') {
            treinamentoWhereClause += ' AND turno = ?';
            treinamentoParams.push(turno);
        }

        // Query 2: Contagem de colaboradores sem treinamento por setor e operação
        const [semTreinamentoCount] = await connection.query(`
            SELECT
                nome_do_processo as setor,
                COALESCE(operacao, 'N/A') as operacao,
                COUNT(*) as total_sem_treinamento
            FROM melhoria_treinamentos_db
            ${treinamentoWhereClause}
            GROUP BY nome_do_processo, operacao
        `, treinamentoParams);

        // Combina os resultados das duas consultas em um único objeto
        const acuracidadeData = {};

        checklistsCount.forEach(row => {
            const key = `${row.checklist_setor}_${row.operacao}`;
            acuracidadeData[key] = {
                setor: row.checklist_setor,
                operacao: row.operacao,
                totalChecklists: row.total_checklists,
                totalSemTreinamento: 0,
            };
        });

        semTreinamentoCount.forEach(row => {
            const key = `${row.setor}_${row.operacao}`;
            if (acuracidadeData[key]) {
                acuracidadeData[key].totalSemTreinamento = row.total_sem_treinamento;
            } else {
                acuracidadeData[key] = {
                    setor: row.setor,
                    operacao: row.operacao,
                    totalChecklists: 0,
                    totalSemTreinamento: row.total_sem_treinamento,
                };
            }
        });

        const finalResult = Object.values(acuracidadeData);
        connection.release();
        res.status(200).json(finalResult);

    } catch (err) {
        console.error('Erro ao buscar dados de acuracidade:', err);
        return res.status(500).json({ error: 'Erro interno do servidor ao buscar dados de acuracidade.' });
    }
});
// NOVA ROTA: Buscar meses e anos distintos com checklists
app.get('/api/melhoria/filtros/meses', async (req, res) => {
    try {
        const [results] = await db.promise().query(`
            SELECT DISTINCT 
                DATE_FORMAT(data_checklist, '%Y-%m') AS mesAno
            FROM melhoria_checklist_db
            ORDER BY mesAno DESC
        `);
        const meses = results.map(row => row.mesAno);
        res.status(200).json(meses);
    } catch (err) {
        console.error('Erro ao buscar meses com checklists:', err);
        res.status(500).json({ error: 'Erro interno do servidor ao buscar meses.' });
    }
});

// ROTA PARA BUSCAR DADOS CONSOLIDADOS DE EFICIÊNCIA DE TREINAMENTO COM FILTROS
app.get('/api/melhoria/eficiencia/consolidado', async (req, res) => {
    const { marca, setor, turno } = req.query;

    try {
        const connection = await db.promise().getConnection();

        // Construção da cláusula WHERE dinamicamente
        let whereClause = 'WHERE 1=1';
        const params = [];

        if (marca && marca !== 'Todos') {
            whereClause += ' AND marca = ?';
            params.push(marca);
        }
        if (setor && setor !== 'Todos') {
            whereClause += ' AND nome_do_processo = ?';
            params.push(setor);
        }
        if (turno && turno !== 'Todos') {
            whereClause += ' AND turno = ?';
            params.push(turno);
        }

        // Query para contar o total de colaboradores por setor e operação na base 'sem treinamento'
        const [treinadosCount] = await connection.query(`
            SELECT 
                nome_do_processo as setor,
                COALESCE(operacao, 'N/A') as operacao,
                COUNT(*) as total_treinados
            FROM melhoria_treinamentos_db
            ${whereClause}
            GROUP BY nome_do_processo, operacao
        `, params);

        // Query para contar o total de colaboradores sem treinamento por setor e operação na base de origem
        // Esta é uma lógica simplificada, mas se houver uma tabela de "treinamentos_ativos",
        // esta query deve ser adaptada para buscar os dados de lá.
        const [semTreinamentoCount] = await connection.query(`
            SELECT
                nome_do_processo as setor,
                COALESCE(operacao, 'N/A') as operacao,
                COUNT(*) as total_sem_treinamento
            FROM melhoria_treinamentos_db
            ${whereClause}
            GROUP BY nome_do_processo, operacao
        `, params);

        // Combina os resultados das duas consultas
        const eficienciaData = {};

        treinadosCount.forEach(row => {
            const key = `${row.setor}_${row.operacao}`;
            eficienciaData[key] = {
                setor: row.setor,
                operacao: row.operacao,
                totalTreinados: row.total_treinados,
                totalSemTreinamento: 0,
            };
        });

        semTreinamentoCount.forEach(row => {
            const key = `${row.setor}_${row.operacao}`;
            if (eficienciaData[key]) {
                eficienciaData[key].totalSemTreinamento = row.total_sem_treinamento;
            } else {
                eficienciaData[key] = {
                    setor: row.setor,
                    operacao: row.operacao,
                    totalTreinados: 0,
                    totalSemTreinamento: row.total_sem_treinamento,
                };
            }
        });

        const finalResult = Object.values(eficienciaData);
        connection.release();
        res.status(200).json(finalResult);

    } catch (err) {
        console.error('Erro ao buscar dados de eficiência:', err);
        return res.status(500).json({ error: 'Erro interno do servidor ao buscar dados de eficiência.' });
    }
});

/* ---------------------------------------------------------- Rotas Melhoria Contínua*/'Cadastro de Operações' /*-------------------------------------------------------------------*/

// Rota para fazer upload da planilha de Operações
app.post('/api/melhoria/operacoes/upload', authenticateToken, upload.single('file'), async (req, res) => {
    if (!req.file) {
        return res.status(400).json({ error: 'Nenhum arquivo foi enviado.' });
    }

    const fileBuffer = req.file.buffer;
    let dataRows = [];

    // Adapte este mapa de colunas conforme sua planilha de operações
    const columnIndices = {
        'nome_do_processo': 0,
        'nome_da_operacao': 1,
    };

    try {
        const workbook = xlsx.read(fileBuffer, { type: 'buffer' });
        const sheetName = 'Dados'; // Altere se o nome da aba for diferente
        if (!workbook.Sheets[sheetName]) {
            return res.status(400).json({ error: `A aba '${sheetName}' não foi encontrada na planilha.` });
        }
        const worksheet = workbook.Sheets[sheetName];

        const sheetData = xlsx.utils.sheet_to_json(worksheet, { header: 1 });

        // Adapte a lógica de verificação de cabeçalho
        let headerRowIndex = -1;
        if (sheetData.length > 0 && sheetData[0][0]?.toString().trim().toLowerCase() === 'nome do processo') {
            headerRowIndex = 0;
        }

        if (headerRowIndex === -1) {
            return res.status(400).json({ error: "Não foi possível encontrar a linha de cabeçalho 'Nome do processo'." });
        }

        dataRows = sheetData.slice(headerRowIndex + 1);

    } catch (e) {
        console.error('Erro ao processar o arquivo:', e);
        return res.status(500).json({ error: `Erro ao processar o arquivo: ${e.message}` });
    }

    const connection = await db.promise().getConnection();

    try {
        await connection.beginTransaction();

        // Deleta todos os registros antigos antes de inserir os novos
        await connection.query('DELETE FROM melhoria_operacoes_list');

        const dbColumns = ['nome_do_processo', 'nome_da_operacao'];
        const query = `INSERT INTO melhoria_operacoes_list (${dbColumns.join(', ')}) VALUES ?`;

        // <<< ALTERAÇÃO AQUI: Filtra as linhas vazias antes de mapear os valores >>>
        const values = dataRows
            .filter(row => row[columnIndices.nome_do_processo] && String(row[columnIndices.nome_do_processo]).trim() !== '')
            .map(row => [
                row[columnIndices.nome_do_processo],
                row[columnIndices.nome_da_operacao],
            ]);

        if (values.length > 0) {
            await connection.query(query, [values]);
        }

        await connection.commit();
        connection.release();

        res.status(201).json({
            message: `Dados da planilha de operações substituídos com sucesso! ${values.length} registros foram inseridos.`
        });
    } catch (dbError) {
        await connection.rollback();
        connection.release();
        console.error('Erro na transação ao substituir dados:', dbError);
        return res.status(500).json({ error: 'Erro ao salvar os dados no banco. A operação foi cancelada.', details: dbError.message });
    }
});
app.get('/api/melhoria/permissao-operacao', authenticateToken, async (req, res) => {
    const { cracha, setor, operacao } = req.query;

    if (!cracha || !setor || !operacao) {
        return res.status(400).json({ error: 'Os parâmetros cracha, setor e operacao são obrigatórios.' });
    }

    const query = `
        SELECT EXISTS(
            SELECT 1 FROM melhoria_treinamentos_list
            WHERE cracha = ? 
            AND nome_do_processo = ?
            AND nome_da_operacao = ?
        ) as tem_permissao;
    `;

    try {
        const [results] = await db.promise().query(query, [cracha, setor, operacao]);
        const temPermissao = results[0].tem_permissao === 1;

        res.status(200).json({ tem_permissao: temPermissao });
    } catch (err) {
        console.error('Erro ao verificar permissão:', err);
        res.status(500).json({ error: 'Erro interno do servidor ao verificar permissão.', details: err.message });
    }
});
// GET: Rota para buscar todos os colaboradores da tabela melhoria_treinamentos_db
app.get('/api/melhoria/colaboradores-sem-treinamento', (req, res) => {
    // A coluna 'id' foi removida da consulta para corrigir o erro.
    const query = "SELECT cracha, colaborador, nome_do_processo, predio, nome_da_celula, turno, operacao,data_cadastro  FROM melhoria_treinamentos_db ORDER BY nome_do_processo ASC, colaborador ASC";
    db.query(query, (err, results) => {
        if (err) {
            console.error("Erro ao buscar colaboradores sem treinamento:", err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        res.status(200).json(results);
    });
});
// ====================================================================
// Rotas de Eficiência de Treinamento
// ====================================================================

// GET: Busca os campos (perguntas) de um checklist de Eficiência
app.get('/api/melhoria/eficiencia/fields', async (req, res) => {
    // Pega o nome do setor dos parâmetros da query
    const { setor } = req.query;

    if (!setor) {
        return res.status(400).json({ error: 'O parâmetro "setor" é obrigatório.' });
    }

    try {
        const connection = await db.promise().getConnection();
        // A busca agora usa o nome do checklist E o nome do setor para ser mais preciso
        const [checklist] = await connection.query(
            "SELECT id FROM melhoria_checklists_tp WHERE nome_checklist = 'Eficiencia de treinamento' AND nome_setor = ? AND ativo = 1 LIMIT 1",
            [setor]
        );

        if (checklist.length === 0) {
            connection.release();
            return res.status(404).json({ error: 'Nenhum checklist ativo de Eficiência de Treinamento encontrado para este setor.' });
        }

        const checklistId = checklist[0].id;
        const [fields] = await connection.query(
            "SELECT id, nome_campo, ativo FROM melhoria_checklist_lista_tp WHERE checklist_id = ? AND ativo = 1 ORDER BY nome_campo ASC",
            [checklistId]
        );

        connection.release();
        res.status(200).json(fields);
    } catch (err) {
        console.error('Erro ao buscar campos de eficiência:', err);
        res.status(500).json({ error: 'Erro interno do servidor.' });
    }
});

// ROTA CORRIGIDA: Salva um novo registro de eficiência
app.post('/api/melhoria/eficiencia/save', async (req, res) => {
    const {
        data_eficiencia, numero_maquina, modelo, numero_serie,
        observacoes, marca, predio, turno, setor, celula,
        eficiencia_data, registrado_por, nome_usuario, cod_cracha,
        cod_barra, eficiencia_setor, operacao, data_hora_confirmacao
    } = req.body;

    console.log('[API EFICIENCIA]: Dados recebidos:', req.body); // Log para depuração

    if (!data_eficiencia || !eficiencia_data || !eficiencia_setor) {
        return res.status(400).json({ error: 'Data, itens de eficiência e setor são obrigatórios.' });
    }

    // Lógica de cálculo dos totais
    let total_aprovado = 0;
    let total_reprovado = 0;
    let total_inconclusivo = 0;
    for (const status of Object.values(eficiencia_data)) {
        if (status === 'Aprovado') total_aprovado++;
        else if (status === 'Reprovado') total_reprovado++;
        else if (status === 'Inconclusivo') total_inconclusivo++;
    }
    const total_itens_avaliados = total_aprovado + total_reprovado;
    let percentual_eficiencia = 0.00;
    if (total_itens_avaliados > 0) {
        percentual_eficiencia = (total_aprovado / total_itens_avaliados) * 100;
    }

    // Formatar a data
    const [dia, mes, ano] = data_eficiencia.split('/');
    const dataSQL = `${ano}-${mes}-${dia}`;
    const eficienciaJsonString = JSON.stringify(eficiencia_data);

    // Verifique se a sua tabela foi criada exatamente com essas colunas.
    const query = `
        INSERT INTO melhoria_eficiencia_db (
            data_eficiencia, numero_maquina, modelo, numero_serie, observacoes, 
            marca, predio, turno, setor, celula, nome_usuario,
            eficiencia_data, total_aprovado, total_reprovado, total_inconclusivo, 
            total_itens_avaliados, percentual_eficiencia, registrado_por,
            cod_cracha, cod_barra, eficiencia_setor, operacao,
            data_hora_confirmacao 
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    `;

    const values = [
        dataSQL,
        numero_maquina,
        modelo,
        numero_serie,
        observacoes,
        marca,
        predio,
        turno,
        setor,
        celula,
        nome_usuario,
        eficienciaJsonString,
        total_aprovado,
        total_reprovado,
        total_inconclusivo,
        total_itens_avaliados,
        percentual_eficiencia.toFixed(2), // Envia como string
        registrado_por,
        cod_cracha,
        cod_barra,
        eficiencia_setor,
        operacao,
        data_hora_confirmacao
    ];

    db.query(query, values, (err, result) => {
        if (err) {
            console.error('[API EFICIENCIA - ERRO]: Erro ao salvar eficiência no banco de dados:', err);
            return res.status(500).json({
                error: 'Erro interno ao salvar eficiência.',
                details: err.sqlMessage // Envia a mensagem de erro do MySQL para ajudar a depurar
            });
        }
        res.status(201).json({ message: 'Registro de eficiência salvo com sucesso!', id: result.insertId });
    });
});

// GET: Busca todos os registros de eficiência com filtros
app.get('/api/melhoria/eficiencia/registros', async (req, res) => {
    try {
        const { marca, setor, predio, celula, turno, data_eficiencia, operacao } = req.query;

        let sql = `
            SELECT 
                id,
                data_eficiencia, 
                numero_maquina,
                modelo,
                numero_serie,
                observacoes,
                marca,
                predio,
                turno,
                setor,
                celula,
                nome_usuario,
                eficiencia_data,
                total_aprovado,
                total_reprovado,
                total_inconclusivo,
                total_itens_avaliados,
                percentual_eficiencia,
                registrado_por,
                cod_cracha,
                eficiencia_setor,
                operacao
            FROM melhoria_eficiencia_db
            WHERE 1=1
        `;

        const params = [];

        if (marca && marca !== 'Todos') {
            sql += ' AND marca = ?';
            params.push(marca);
        }
        if (setor && setor !== 'Todos') {
            sql += ' AND eficiencia_setor = ?';
            params.push(setor);
        }
        if (predio && predio !== 'Todos') {
            sql += ' AND predio = ?';
            params.push(predio);
        }
        if (celula && celula !== 'Todos') {
            sql += ' AND celula = ?';
            params.push(celula);
        }
        if (turno && turno !== 'Todos') {
            sql += ' AND turno = ?';
            params.push(turno);
        }
        if (data_eficiencia) {
            sql += ' AND DATE(data_eficiencia) = ?';
            params.push(data_eficiencia);
        }
        if (operacao && operacao !== 'Todos') {
            sql += ' AND operacao = ?';
            params.push(operacao);
        }

        sql += ' ORDER BY data_eficiencia DESC';

        const [rows] = await db.promise().query(sql, params);
        res.json(rows);

    } catch (err) {
        console.error('Erro ao buscar registros de eficiência:', err);
        res.status(500).json({ error: 'Erro interno do servidor', details: err.message });
    }
});

// PUT: Atualiza um registro de eficiência existente
app.put('/api/melhoria/eficiencia/registros/:id', async (req, res) => {
    const { id } = req.params;
    const {
        data_eficiencia, numero_maquina, modelo, numero_serie, observacoes,
        marca, predio, turno, setor, celula, nome_usuario,
        eficiencia_data, registrado_por, eficiencia_setor, operacao,
        data_hora_confirmacao
    } = req.body;

    let total_aprovado = 0;
    let total_reprovado = 0;
    let total_inconclusivo = 0;
    for (const status of Object.values(eficiencia_data)) {
        if (status === 'Aprovado') total_aprovado++;
        else if (status === 'Reprovado') total_reprovado++;
        else if (status === 'Inconclusivo') total_inconclusivo++;
    }
    const total_itens_avaliados = total_aprovado + total_reprovado;
    let percentual_eficiencia = 0.00;
    if (total_itens_avaliados > 0) {
        percentual_eficiencia = (total_aprovado / total_itens_avaliados) * 100;
    }

    const [dia, mes, ano] = data_eficiencia.split('/');
    const dataSQL = `${ano}-${mes}-${dia}`;
    const eficienciaJsonString = JSON.stringify(eficiencia_data);

    const query = `
        UPDATE melhoria_eficiencia_db SET
            data_eficiencia = ?, numero_maquina = ?, modelo = ?, numero_serie = ?,
            observacoes = ?, marca = ?, predio = ?, turno = ?, setor = ?, celula = ?,
            nome_usuario = ?, eficiencia_data = ?, total_aprovado = ?, total_reprovado = ?,
            total_inconclusivo = ?, total_itens_avaliados = ?, percentual_eficiencia = ?,
            registrado_por = ?, eficiencia_setor = ?, operacao = ?, data_hora_confirmacao = ?
        WHERE id = ?
    `;
    const values = [
        dataSQL, numero_maquina, modelo, numero_serie, observacoes,
        marca, predio, turno, setor, celula, nome_usuario,
        eficienciaJsonString, total_aprovado, total_reprovado, total_inconclusivo,
        total_itens_avaliados, percentual_eficiencia.toFixed(2), registrado_por,
        eficiencia_setor, operacao, data_hora_confirmacao, id
    ];

    db.query(query, values, (err, result) => {
        if (err) {
            console.error('Erro ao atualizar registro de eficiência:', err);
            return res.status(500).json({ error: 'Erro interno ao atualizar registro de eficiência.' });
        }
        if (result.affectedRows === 0) {
            return res.status(404).json({ error: 'Registro não encontrado para atualização.' });
        }
        res.status(200).json({ message: 'Registro de eficiência atualizado com sucesso!' });
    });
});

// DELETE: Exclui um registro de eficiência
app.delete('/api/melhoria/eficiencia/registros/:id', async (req, res) => {
    const { id } = req.params;
    const query = 'DELETE FROM melhoria_eficiencia_db WHERE id = ?';
    db.query(query, [id], (err, result) => {
        if (err) {
            console.error('Erro ao excluir registro de eficiência:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        if (result.affectedRows === 0) {
            return res.status(404).json({ error: 'Registro não encontrado para exclusão.' });
        }
        res.status(200).json({ message: 'Registro de eficiência excluído com sucesso!' });
    });
});
// GET: Rota para buscar todos os turnos (sem filtro)
app.get('/api/melhoria/filtros/all-turnos', (req, res) => {
    const query = "SELECT DISTINCT nome_turno AS value FROM PCPCA162 WHERE nome_turno IS NOT NULL AND nome_turno <> '' ORDER BY nome_turno";
    db.query(query, (err, results) => {
        if (err) {
            console.error("Erro ao buscar todos os turnos:", err);
            return res.status(500).json({ error: 'Erro ao buscar turnos.' });
        }
        res.status(200).json(results.map(r => r.value));
    });
});


/* ---------------------------------------------------------- Rotas SSMA*/'Biometria' /*-------------------------------------------------------------------*/

// Rota para registrar a biometria do colaborador para rotação de função
app.post('/api/ssma/rotacao-funcao/registrar-biometria', authenticateToken, (req, res) => {
    const { cod_cracha, processo } = req.body;

    if (!cod_cracha || !processo) {
        return res.status(400).json({ error: 'Código do crachá e nome do processo são obrigatórios.' });
    }

    const query = `
        INSERT INTO appssma_saude_biometria_db (cod_cracha, processo, data_registro)
        VALUES (?, ?, NOW())
    `;

    db.query(query, [cod_cracha, processo], (err, result) => {
        if (err) {
            console.error('Erro ao registrar biometria de rotação de função:', err);
            return res.status(500).json({ error: 'Erro interno do servidor ao salvar o registro.' });
        }

        res.status(201).json({
            message: 'Registro de biometria salvo com sucesso!',
            id: result.insertId
        });
    });
});

// Rota para cadastrar um novo usuário e sua biometria na área de Saúde
app.post('/api/saude/users/register', authenticateToken, (req, res) => {
    const { cracha, nome, setor, celula, turno, biometric_signature } = req.body;

    if (!cracha || !nome || !biometric_signature) {
        return res.status(400).json({ error: 'Crachá, nome e assinatura biométrica são obrigatórios.' });
    }

    const query = `
        INSERT INTO appssma_saude_users_db (cracha, nome, setor, celula, turno, biometric_signature)
        VALUES (?, ?, ?, ?, ?, ?)
    `;

    db.query(query, [cracha, nome, setor, celula, turno, biometric_signature], (err, result) => {
        if (err) {
            console.error('Erro ao cadastrar usuário na área de Saúde:', err);
            // Verifica se o erro é de duplicidade de crachá ou biometria
            if (err.code === 'ER_DUP_ENTRY') {
                return res.status(409).json({ error: 'Crachá ou assinatura biométrica já existem.' });
            }
            return res.status(500).json({ error: 'Erro interno do servidor ao salvar o registro.' });
        }

        res.status(201).json({
            message: 'Usuário cadastrado com sucesso!',
            id: result.insertId
        });
    });
});

// Rota para salvar/atualizar a biometria de um usuário na tabela user_login
app.put('/api/users/biometria', authenticateToken, (req, res) => {
    const { cracha, template_biometrico } = req.body;

    // Validação básica
    if (!cracha || !template_biometrico) {
        return res.status(400).json({ error: 'Crachá e template biométrico são obrigatórios.' });
    }

    // Atualiza o campo template_biometrico na tabela user_login
    const query = 'UPDATE user_login SET template_biometrico = ? WHERE cracha = ?';

    db.query(query, [template_biometrico, cracha], (err, result) => {
        if (err) {
            console.error('Erro ao salvar biometria no user_login:', err);
            return res.status(500).json({ error: 'Erro interno do servidor ao salvar biometria.' });
        }

        if (result.affectedRows === 0) {
            return res.status(404).json({ error: 'Usuário não encontrado para o crachá informado.' });
        }

        res.status(200).json({ message: 'Biometria vinculada ao usuário com sucesso!' });

    });
});

// --- SETORES ---
app.get('/api/ssma/setores', authenticateToken, (req, res) => {
    db.query('SELECT * FROM ssma_saude_rotacao_setores ORDER BY nome_setor ASC', (err, results) => {
        if (err) return res.status(500).json({ error: 'Erro ao buscar setores.' });
        res.json(results);
    });
});

app.post('/api/ssma/setores', authenticateToken, (req, res) => {
    const { nome_setor } = req.body;
    db.query('INSERT INTO ssma_saude_rotacao_setores (nome_setor) VALUES (?)', [nome_setor], (err, result) => {
        if (err) return res.status(500).json({ error: 'Erro ao salvar.' });
        res.status(201).json({ message: 'Salvo com sucesso!', id: result.insertId });
    });
});

app.put('/api/ssma/setores/:id', authenticateToken, (req, res) => {
    const { nome_setor } = req.body;
    const { id } = req.params;
    db.query('UPDATE ssma_saude_rotacao_setores SET nome_setor = ? WHERE id = ?', [nome_setor, id], (err, result) => {
        if (err) return res.status(500).json({ error: 'Erro ao atualizar.' });
        res.json({ message: 'Atualizado com sucesso!' });
    });
});

app.delete('/api/ssma/setores/:id', authenticateToken, (req, res) => {
    const { id } = req.params;
    db.query('DELETE FROM ssma_saude_rotacao_setores WHERE id = ?', [id], (err, result) => {
        if (err) return res.status(500).json({ error: 'Erro ao deletar.' });
        res.json({ message: 'Deletado com sucesso!' });
    });
});

// --- TURNOS ---
app.get('/api/ssma/turnos', authenticateToken, (req, res) => {
    db.query('SELECT * FROM ssma_saude_rotacao_turnos ORDER BY nome_turno ASC', (err, results) => {
        if (err) return res.status(500).json({ error: 'Erro ao buscar turnos.' });
        res.json(results);
    });
});

app.post('/api/ssma/turnos', authenticateToken, (req, res) => {
    const { nome_turno } = req.body;
    db.query('INSERT INTO ssma_saude_rotacao_turnos (nome_turno) VALUES (?)', [nome_turno], (err, result) => {
        if (err) return res.status(500).json({ error: 'Erro ao salvar.' });
        res.status(201).json({ message: 'Salvo com sucesso!', id: result.insertId });
    });
});

app.put('/api/ssma/turnos/:id', authenticateToken, (req, res) => {
    const { nome_turno } = req.body;
    const { id } = req.params;
    db.query('UPDATE ssma_saude_rotacao_turnos SET nome_turno = ? WHERE id = ?', [nome_turno, id], (err, result) => {
        if (err) return res.status(500).json({ error: 'Erro ao atualizar.' });
        res.json({ message: 'Atualizado com sucesso!' });
    });
});

app.delete('/api/ssma/turnos/:id', authenticateToken, (req, res) => {
    const { id } = req.params;
    db.query('DELETE FROM ssma_saude_rotacao_turnos WHERE id = ?', [id], (err, result) => {
        if (err) return res.status(500).json({ error: 'Erro ao deletar.' });
        res.json({ message: 'Deletado com sucesso!' });
    });
});

// --- CÉLULAS ---
app.get('/api/ssma/celulas', authenticateToken, (req, res) => {
    const query = `
        SELECT c.*, s.nome_setor 
        FROM ssma_saude_rotacao_celulas c 
        JOIN ssma_saude_rotacao_setores s ON c.setor_id = s.id 
        ORDER BY s.nome_setor, c.nome_celula`;
    db.query(query, (err, results) => {
        if (err) return res.status(500).json({ error: 'Erro ao buscar células.' });
        res.json(results);
    });
});

app.post('/api/ssma/celulas', authenticateToken, (req, res) => {
    const { nome_celula, setor_id } = req.body;
    db.query('INSERT INTO ssma_saude_rotacao_celulas (nome_celula, setor_id) VALUES (?, ?)', [nome_celula, setor_id], (err, result) => {
        if (err) return res.status(500).json({ error: 'Erro ao salvar.' });
        res.status(201).json({ message: 'Salvo com sucesso!', id: result.insertId });
    });
});

app.put('/api/ssma/celulas/:id', authenticateToken, (req, res) => {
    const { nome_celula, setor_id } = req.body;
    const { id } = req.params;
    db.query('UPDATE ssma_saude_rotacao_celulas SET nome_celula = ?, setor_id = ? WHERE id = ?', [nome_celula, setor_id, id], (err, result) => {
        if (err) return res.status(500).json({ error: 'Erro ao atualizar.' });
        res.json({ message: 'Atualizado com sucesso!' });
    });
});

app.delete('/api/ssma/celulas/:id', authenticateToken, (req, res) => {
    const { id } = req.params;
    db.query('DELETE FROM ssma_saude_rotacao_celulas WHERE id = ?', [id], (err, result) => {
        if (err) return res.status(500).json({ error: 'Erro ao deletar.' });
        res.json({ message: 'Deletado com sucesso!' });
    });
});

// --- NÍVEL DE RISCOS (ATUALIZADO COM REGRAS DE TRANSIÇÃO) ---
app.get('/api/ssma/nivel-riscos', authenticateToken, (req, res) => {
    db.query('SELECT * FROM ssma_saude_rotacao_nivel_riscos ORDER BY nivel ASC', (err, results) => {
        if (err) return res.status(500).json({ error: 'Erro ao buscar níveis de risco.' });

        // Converte a string JSON de volta para Array antes de enviar para o App (opcional, mas ajuda)
        const formatedResults = results.map(r => ({
            ...r,
            proximos_niveis: r.proximos_niveis ? JSON.parse(r.proximos_niveis) : []
        }));

        res.json(formatedResults);
    });
});

app.post('/api/ssma/nivel-riscos', authenticateToken, (req, res) => {
    // Recebe 'proximos_niveis' (Array de IDs ou String JSON)
    const { nivel, qtd_horas, risco, cor_hex, proximos_niveis } = req.body;

    if (!nivel || qtd_horas === undefined || qtd_horas === null || !risco) {
        return res.status(400).json({ error: 'Campos obrigatórios faltando.' });
    }

    const corFinal = cor_hex || '#FF0000';
    // Converte o array para String para salvar no banco
    const regrasJson = JSON.stringify(proximos_niveis || []);

    db.query('INSERT INTO ssma_saude_rotacao_nivel_riscos (nivel, qtd_horas, risco, cor_hex, proximos_niveis) VALUES (?, ?, ?, ?, ?)',
        [nivel, qtd_horas, risco, corFinal, regrasJson], (err, result) => {
            if (err) return res.status(500).json({ error: 'Erro ao salvar.' });
            res.status(201).json({ message: 'Salvo com sucesso!', id: result.insertId });
        });
});

app.put('/api/ssma/nivel-riscos/:id', authenticateToken, (req, res) => {
    const { nivel, qtd_horas, risco, cor_hex, proximos_niveis } = req.body;
    const { id } = req.params;

    const corFinal = cor_hex || '#FF0000';
    const regrasJson = JSON.stringify(proximos_niveis || []);

    db.query('UPDATE ssma_saude_rotacao_nivel_riscos SET nivel = ?, qtd_horas = ?, risco = ?, cor_hex = ?, proximos_niveis = ? WHERE id = ?',
        [nivel, qtd_horas, risco, corFinal, regrasJson, id], (err, result) => {
            if (err) return res.status(500).json({ error: 'Erro ao atualizar.' });
            res.json({ message: 'Atualizado com sucesso!' });
        });
});

app.delete('/api/ssma/nivel-riscos/:id', authenticateToken, (req, res) => {
    const { id } = req.params;
    db.query('DELETE FROM ssma_saude_rotacao_nivel_riscos WHERE id = ?', [id], (err, result) => {
        if (err) return res.status(500).json({ error: 'Erro ao deletar.' });
        res.json({ message: 'Deletado com sucesso!' });
    });
});

// --- USUÁRIOS (ROTAÇÃO) ---
app.get('/api/ssma/usuarios-rotacao', authenticateToken, (req, res) => {
    const query = `
        SELECT 
            u.id, 
            u.nome, 
            u.cracha, 
            u.template_biometrico,
            -- Joins para pegar os nomes
            s.nome_setor,
            c.nome_celula,
            t.nome_turno
        FROM ssma_saude_rotacao_usuarios u
        LEFT JOIN ssma_saude_rotacao_setores s ON u.setor_id = s.id
        LEFT JOIN ssma_saude_rotacao_celulas c ON u.celula_id = c.id
        LEFT JOIN ssma_saude_rotacao_turnos t ON u.turno_id = t.id
        ORDER BY u.nome ASC
    `;

    db.query(query, (err, results) => {
        if (err) {
            console.error("Erro ao buscar usuários:", err);
            return res.status(500).json({ error: 'Erro ao buscar usuários.' });
        }
        res.json(results);
    });
});

app.post('/api/ssma/usuarios-rotacao', authenticateToken, (req, res) => {
    // <<< ATUALIZADO: Recebe 'template_biometrico' >>>
    const { nome, cracha, setor_id, celula_id, turno_id, template_biometrico } = req.body;

    if (!nome || !cracha) {
        return res.status(400).json({ error: 'Nome e Crachá são obrigatórios.' });
    }

    const query = `
        INSERT INTO ssma_saude_rotacao_usuarios (nome, cracha, setor_id, celula_id, turno_id, template_biometrico) 
        VALUES (?, ?, ?, ?, ?, ?)
    `;

    db.query(query, [nome, cracha, setor_id, celula_id, turno_id, template_biometrico || null], (err, result) => {
        if (err) {
            if (err.code === 'ER_DUP_ENTRY') return res.status(409).json({ error: 'Crachá já cadastrado.' });
            return res.status(500).json({ error: 'Erro ao salvar usuário.' });
        }
        res.status(201).json({ message: 'Usuário salvo com sucesso!', id: result.insertId });
    });
});

app.put('/api/ssma/usuarios-rotacao/:id', authenticateToken, (req, res) => {
    // <<< ATUALIZADO: Recebe 'template_biometrico' >>>
    const { nome, cracha, setor_id, celula_id, turno_id, template_biometrico } = req.body;
    const { id } = req.params;

    const query = `
        UPDATE ssma_saude_rotacao_usuarios 
        SET nome = ?, cracha = ?, setor_id = ?, celula_id = ?, turno_id = ?, template_biometrico = ?
        WHERE id = ?
    `;

    db.query(query, [nome, cracha, setor_id, celula_id, turno_id, template_biometrico || null, id], (err, result) => {
        if (err) return res.status(500).json({ error: 'Erro ao atualizar usuário.' });
        res.json({ message: 'Usuário atualizado com sucesso!' });
    });
});

// 4. DELETAR USUÁRIO (DELETE) - A rota que estava faltando!

// ROTA PARA REGISTRAR ROTAÇÃO (COM VALIDAÇÃO DE REGRAS DE RISCO)
app.post('/api/ssma/rotacao/registrar', async (req, res) => {
    const { template_biometrico, operacao_id, celula_id } = req.body;

    if (!template_biometrico) return res.status(400).json({ error: 'Template ausente.' });

    try {
        console.log("--> [ROTAÇÃO] Iniciando...");

        // 1. Identificação Biométrica
        const [usuarios] = await db.promise().query(
            "SELECT id, nome, template_biometrico FROM ssma_saude_rotacao_usuarios WHERE template_biometrico IS NOT NULL AND LENGTH(template_biometrico) > 50"
        );

        let usuarioIdentificado = null;
        for (const usuario of usuarios) {
            const isMatch = await verifyBiometry(template_biometrico, usuario.template_biometrico);
            if (isMatch) {
                usuarioIdentificado = usuario;
                console.log(`--> [MATCH] Usuário: ${usuario.nome}`);
                break;
            }
        }

        if (!usuarioIdentificado) {
            return res.status(404).json({ error: 'Biometria não identificada.' });
        }

        // ==================================================================
        // PREPARAÇÃO PARA VALIDAÇÃO DE RISCO
        // ==================================================================

        let riscoOrigemNome = null;
        let idOperacaoAnterior = null; // Para evitar validar SAÍDA da mesma operação

        // A. Verifica se há registro ABERTO (Troca Direta)
        const [registroAberto] = await db.promise().query(
            `SELECT r.id, r.operacao_id, o.risco as risco_atual_nome 
             FROM ssma_saude_rotacao_registros r
             JOIN ssma_saude_rotacao_operacoes o ON r.operacao_id = o.id
             WHERE r.usuario_id = ? AND r.data_fim IS NULL`,
            [usuarioIdentificado.id]
        );

        if (registroAberto.length > 0) {
            // Está trabalhando agora
            riscoOrigemNome = registroAberto[0].risco_atual_nome;
            idOperacaoAnterior = registroAberto[0].operacao_id;
        } else {
            // Não está trabalhando, mas vamos ver o ÚLTIMO FECHADO HOJE (Histórico recente)
            const [ultimoRegistro] = await db.promise().query(
                `SELECT r.operacao_id, o.risco as risco_anterior_nome 
                 FROM ssma_saude_rotacao_registros r
                 JOIN ssma_saude_rotacao_operacoes o ON r.operacao_id = o.id
                 WHERE r.usuario_id = ? AND r.data_fim IS NOT NULL 
                 AND DATE(r.data_fim) = CURDATE()
                 ORDER BY r.data_fim DESC LIMIT 1`,
                [usuarioIdentificado.id]
            );

            if (ultimoRegistro.length > 0) {
                riscoOrigemNome = ultimoRegistro[0].risco_anterior_nome;
                // Não definimos idOperacaoAnterior aqui porque ele já saiu, 
                // então entrar na mesma operação de novo contaria como nova entrada, sujeita a regras.
            }
        }

        // ==================================================================
        // VALIDAÇÃO DAS REGRAS (Se identificamos um risco anterior/atual)
        // ==================================================================

        // Só valida se:
        // 1. Existe um risco de origem (está trabalhando ou trabalhou hoje).
        // 2. Não é apenas uma SAÍDA da mesma operação que está aberta.
        if (riscoOrigemNome && (!idOperacaoAnterior || parseInt(operacao_id) !== idOperacaoAnterior)) {

            // B. Busca as regras do risco DE ORIGEM
            const [regraRiscoOrigem] = await db.promise().query(
                "SELECT proximos_niveis FROM ssma_saude_rotacao_nivel_riscos WHERE risco = ?",
                [riscoOrigemNome]
            );

            // C. Busca o risco da operação DE DESTINO
            const [dadosOperacaoAlvo] = await db.promise().query(
                "SELECT risco FROM ssma_saude_rotacao_operacoes WHERE id = ?",
                [operacao_id]
            );

            if (regraRiscoOrigem.length > 0 && dadosOperacaoAlvo.length > 0) {
                let allowedIds = [];
                try {
                    allowedIds = JSON.parse(regraRiscoOrigem[0].proximos_niveis || '[]');
                } catch (e) { allowedIds = []; }

                const nomeRiscoDestino = dadosOperacaoAlvo[0].risco;

                // D. Descobre o ID do risco de destino
                const [dadosRiscoDestino] = await db.promise().query(
                    "SELECT id FROM ssma_saude_rotacao_nivel_riscos WHERE risco = ?",
                    [nomeRiscoDestino]
                );

                if (dadosRiscoDestino.length > 0) {
                    const idRiscoDestino = dadosRiscoDestino[0].id;

                    // E. VERIFICAÇÃO FINAL: O destino é permitido?
                    if (allowedIds.length > 0 && !allowedIds.includes(idRiscoDestino)) {
                        console.log(`--> [BLOQUEIO] De '${riscoOrigemNome}' para '${nomeRiscoDestino}' negado.`);

                        return res.status(409).json({
                            error: 'Transição Bloqueada',
                            details: `Sua última atividade foi '${riscoOrigemNome}'. As regras exigem rotação para um nível diferente de '${nomeRiscoDestino}'.`
                        });
                    }
                }
            }
        }
        // ==================================================================


        // 3. Execução do Registro (Se passou na validação)
        if (registroAberto.length > 0) {
            // Se for a mesma operação aberta -> SAÍDA
            if (parseInt(operacao_id) === registroAberto[0].operacao_id) {
                await db.promise().query("UPDATE ssma_saude_rotacao_registros SET data_fim = NOW(), status = 'Concluído' WHERE id = ?", [registroAberto[0].id]);
                return res.json({ message: 'Saída registrada!', tipo: 'SAIDA', usuario_nome: usuarioIdentificado.nome });
            }
            // Se for outra operação -> TROCA
            else {
                await db.promise().query("UPDATE ssma_saude_rotacao_registros SET data_fim = NOW(), status = 'Concluído' WHERE id = ?", [registroAberto[0].id]);
                await db.promise().query("INSERT INTO ssma_saude_rotacao_registros (usuario_id, operacao_id, celula_id, data_inicio, status) VALUES (?, ?, ?, NOW(), 'Em Andamento')", [usuarioIdentificado.id, operacao_id, celula_id]);
                return res.json({ message: 'Troca de função realizada!', tipo: 'TROCA', usuario_nome: usuarioIdentificado.nome });
            }
        } else {
            // ENTRADA (Validada pelo histórico do dia)
            await db.promise().query("INSERT INTO ssma_saude_rotacao_registros (usuario_id, operacao_id, celula_id, data_inicio, status) VALUES (?, ?, ?, NOW(), 'Em Andamento')", [usuarioIdentificado.id, operacao_id, celula_id]);
            return res.json({ message: 'Entrada registrada!', tipo: 'ENTRADA', usuario_nome: usuarioIdentificado.nome });
        }

    } catch (error) {
        console.error("Erro rotação:", error);
        return res.status(500).json({ error: 'Erro interno.', details: error.message });
    }
});
/* -------------------- ROTAÇÃO DE FUNÇÃO - NOVAS ROTAS -------------------- */

// 1. GET: Listar Todas as Operações (Para a tela de Gerenciamento)
app.get('/api/ssma/operacoes', authenticateToken, (req, res) => {
    const query = `
        SELECT 
            o.id, 
            o.nome_operacao, 
            o.risco as risco_operacao, -- Nome salvo na operação
            nr.risco as risco_tabela_nivel, -- Nome achado no JOIN
            nr.qtd_horas, -- As horas que queremos
            nr.cor_hex,
            o.cod_operacao, 
            o.setor_id, 
            o.foto_url,
            s.nome_setor
        FROM ssma_saude_rotacao_operacoes o
        LEFT JOIN ssma_saude_rotacao_setores s ON o.setor_id = s.id
        -- JOIN tentando ignorar espaços
        LEFT JOIN ssma_saude_rotacao_nivel_riscos nr 
        ON TRIM(o.risco) = TRIM(nr.risco)
        ORDER BY o.nome_operacao ASC
    `;

    db.query(query, (err, results) => {
        if (err) {
            console.error("Erro SQL:", err);
            return res.status(500).json({ error: 'Erro ao buscar operações.' });
        }

        // === LOG DE DEBUG PARA VOCÊ VER NO TERMINAL ===
        console.log("\n--- DEBUG: GET OPERACOES ---");
        if (results.length > 0) {
            // Mostra apenas o primeiro resultado para não poluir, mas detalhado
            const r = results[0];
            console.log(`Operação: ${r.nome_operacao}`);
            console.log(`Risco na Op: '${r.risco_operacao}'`);
            console.log(`Risco no Nível (Match): '${r.risco_tabela_nivel}'`);
            console.log(`Horas Encontradas: ${r.qtd_horas}`);

            // Verifica se falhou o JOIN
            if (r.risco_tabela_nivel === null) {
                console.warn("⚠️ ALERTA: O JOIN falhou! O risco salvo na operação não bate com nenhum na tabela de níveis.");
            }
        } else {
            console.log("Nenhuma operação encontrada.");
        }
        console.log("----------------------------\n");
        // ==============================================

        const treatedResults = results.map(row => ({
            ...row,
            risco: row.risco_operacao, // Mantém compatibilidade com o front
            qtd_horas: parseFloat(row.qtd_horas) || 0,
            cor_hex: row.cor_hex || '#808080',
            nome_setor: row.nome_setor || 'Sem Setor'
        }));

        res.json(treatedResults);
    });
});
// 3. POST: Criar Operação (Com Upload de Foto)
app.post('/api/ssma/operacoes', authenticateToken, uploadOperacoes.single('foto'), (req, res) => {
    const { nome_operacao, cod_operacao, setor_id, risco } = req.body;

    const foto_url = req.file ? `uploads/operacoes_fotos/${req.file.filename}` : null;

    if (!nome_operacao || !risco || !setor_id) {
        if (req.file) fs.unlinkSync(req.file.path);
        return res.status(400).json({ error: 'Campos obrigatórios faltando.' });
    }

    // CORREÇÃO: Removemos 'qtd_horas' e 'cor_hex' do INSERT
    const query = `
        INSERT INTO ssma_saude_rotacao_operacoes 
        (nome_operacao, cod_operacao, setor_id, risco, foto_url) 
        VALUES (?, ?, ?, ?, ?)
    `;

    db.query(query, [nome_operacao, cod_operacao || '', setor_id, risco, foto_url], (err, result) => {
        if (err) {
            console.error("Erro SQL POST:", err);
            if (req.file) fs.unlinkSync(req.file.path);
            return res.status(500).json({ error: 'Erro ao salvar no banco.' });
        }
        res.status(201).json({ message: 'Salvo com sucesso!', id: result.insertId });
    });
});
// 4. PUT: Atualizar Operação (Com Upload de Foto)
app.put('/api/ssma/operacoes/:id', authenticateToken, uploadOperacoes.single('foto'), (req, res) => {
    const { id } = req.params;
    const { nome_operacao, cod_operacao, setor_id, risco } = req.body;

    let novaFotoUrl = null;
    if (req.file) {
        novaFotoUrl = `uploads/operacoes_fotos/${req.file.filename}`;

        // Deleta foto antiga
        db.query('SELECT foto_url FROM ssma_saude_rotacao_operacoes WHERE id = ?', [id], (err, results) => {
            if (!err && results.length > 0 && results[0].foto_url) {
                const oldPath = path.join(__dirname, results[0].foto_url);
                if (fs.existsSync(oldPath)) fs.unlink(oldPath, () => { });
            }
        });
    }

    // CORREÇÃO: Removemos 'qtd_horas' e 'cor_hex' do UPDATE também
    let query = 'UPDATE ssma_saude_rotacao_operacoes SET nome_operacao=?, cod_operacao=?, setor_id=?, risco=?';
    let params = [nome_operacao, cod_operacao, setor_id, risco];

    if (novaFotoUrl) {
        query += ', foto_url=?';
        params.push(novaFotoUrl);
    }

    query += ' WHERE id=?';
    params.push(id);

    db.query(query, params, (err, result) => {
        if (err) {
            console.error("Erro SQL PUT:", err);
            if (req.file) fs.unlinkSync(req.file.path);
            return res.status(500).json({ error: 'Erro ao atualizar.' });
        }
        res.json({ message: 'Atualizado com sucesso!' });
    });
});
// 5. DELETE: Excluir Operação (e sua foto)
app.delete('/api/ssma/operacoes/:id', authenticateToken, async (req, res) => {
    const { id } = req.params;

    try {
        console.log(`--> [DELETE] Solicitada exclusão da operação ID: ${id}`);

        // 1. Limpar registros de histórico vinculados a esta operação (Evita erro de Foreign Key)
        await db.promise().query(
            "DELETE FROM ssma_saude_rotacao_registros WHERE operacao_id = ?",
            [id]
        );
        console.log("    [INFO] Histórico de registros da operação limpo.");

        // 2. Buscar a foto para apagar do disco
        const [rows] = await db.promise().query(
            "SELECT foto_url FROM ssma_saude_rotacao_operacoes WHERE id = ?",
            [id]
        );

        if (rows.length > 0 && rows[0].foto_url) {
            // Constrói o caminho absoluto para deletar o arquivo
            // Remove prefixos de URL se houver e normaliza o caminho
            let relativePath = rows[0].foto_url.replace(/^http.*\/uploads/, 'uploads');
            const absolutePath = path.join(__dirname, relativePath);

            if (fs.existsSync(absolutePath)) {
                fs.unlink(absolutePath, (err) => {
                    if (err) console.error("    [ERRO] Falha ao apagar arquivo de imagem:", err);
                    else console.log("    [INFO] Imagem deletada do disco.");
                });
            }
        }

        // 3. Deletar a Operação
        const [result] = await db.promise().query(
            "DELETE FROM ssma_saude_rotacao_operacoes WHERE id = ?",
            [id]
        );

        if (result.affectedRows === 0) {
            return res.status(404).json({ error: 'Operação não encontrada.' });
        }

        console.log("    [SUCESSO] Operação excluída.");
        res.json({ message: 'Operação e histórico deletados com sucesso!' });

    } catch (error) {
        console.error("Erro crítico ao deletar operação:", error);
        // Retorna o erro detalhado para o Frontend saber o que houve
        res.status(500).json({
            error: 'Erro ao excluir operação.',
            details: error.message,
            sqlMessage: error.sqlMessage
        });
    }
});





// 1. Buscar Células por Setor
app.get('/api/ssma/celulas/por-setor/:setorId', authenticateToken, (req, res) => {
    const { setorId } = req.params;
    const query = 'SELECT * FROM ssma_saude_rotacao_celulas WHERE setor_id = ? ORDER BY nome_celula ASC';
    db.query(query, [setorId], (err, results) => {
        if (err) return res.status(500).json({ error: 'Erro ao buscar células.' });
        res.json(results);
    });
});
// 2. GET: Listar Operações por Célula (COM LOGS DE DEBUG)
app.get('/api/ssma/operacoes/por-celula/:celulaId', authenticateToken, (req, res) => {
    const { celulaId } = req.params;

    const query = `
        SELECT 
            o.id, 
            o.nome_operacao, 
            o.cod_operacao,
            o.risco, 
            o.foto_url,
            nr.qtd_horas, 
            nr.cor_hex,
            
            CAST(
                (
                    SELECT JSON_ARRAYAGG(
                        JSON_OBJECT(
                            'nome', u.nome,
                            'data_inicio', DATE_FORMAT(r.data_inicio, '%Y-%m-%d %H:%i:%s'),
                            'data_fim', DATE_FORMAT(r.data_fim, '%Y-%m-%d %H:%i:%s'),
                            'status', r.status
                        )
                    )
                    FROM ssma_saude_rotacao_registros r
                    JOIN ssma_saude_rotacao_usuarios u ON r.usuario_id = u.id
                    WHERE r.operacao_id = o.id 
                    AND DATE(r.data_inicio) = CURDATE()
                    -- Garante que pega histórico desta célula específica
                    AND r.celula_id = c.id
                )
            AS CHAR) as historico_dia

        FROM ssma_saude_rotacao_operacoes o
        JOIN ssma_saude_rotacao_celulas c ON o.setor_id = c.setor_id
        LEFT JOIN ssma_saude_rotacao_nivel_riscos nr ON o.risco = nr.risco
        WHERE c.id = ?
        
        -- AGRUPAMENTO COMPLETO PARA EVITAR ERRO SQL 1055
        GROUP BY 
            o.id, 
            o.nome_operacao, 
            o.cod_operacao, 
            o.risco, 
            o.foto_url, 
            nr.qtd_horas, 
            nr.cor_hex
            
        ORDER BY o.nome_operacao ASC
    `;

    db.query(query, [celulaId], (err, results) => {
        if (err) {
            console.error("[DEBUG API] Erro SQL:", err);
            return res.status(500).json({ error: 'Erro ao buscar operações.' });
        }
        res.json(results);
    });
});

// ROTA PARA REGISTRAR ROTAÇÃO (COM VALIDAÇÃO DE REGRA DE RISCO)
function calcularMatchingScore(templateCapturado, templateBanco) {
    // ------------------------------------------------------------------------
    // AQUI ENTRA A LÓGICA REAL DO SEU SDK DE BIOMETRIA
    // Exemplo: Executar o CLI passando os dois templates para comparar
    // const score = execSync(`scanner_cli.exe compare "${templateCapturado}" "${templateBanco}"`);
    // ------------------------------------------------------------------------

    // --- SIMULAÇÃO APENAS PARA TESTE (Remova em produção) ---
    // Se as strings forem idênticas, 100%. Se não, 0%. 
    // Na vida real, digitais diferentes nunca são idênticas, por isso precisa do SDK.
    if (templateCapturado === templateBanco) return 100;

    // Retorna um valor fictício para teste se não for igual
    return 0;
}

// ROTA PARA REGISTRAR ROTAÇÃO (COM COMPARAÇÃO 1:N E MATCHING SCORE)
app.post('/api/ssma/rotacao/registrar', async (req, res) => {
    const { template_biometrico, operacao_id, celula_id } = req.body;

    if (!template_biometrico) return res.status(400).json({ error: 'Template ausente.' });

    try {
        console.log("\n--- [ROTAÇÃO] Nova validação iniciada ---");

        // 1. Identificação (1:N)
        const [usuarios] = await db.promise().query(
            "SELECT id, nome, template_biometrico FROM ssma_saude_rotacao_usuarios WHERE template_biometrico IS NOT NULL AND LENGTH(template_biometrico) > 50"
        );

        let usuarioIdentificado = null;
        for (const usuario of usuarios) {
            if (await verifyBiometry(template_biometrico, usuario.template_biometrico)) {
                usuarioIdentificado = usuario;
                console.log(`> Usuário Identificado: ${usuario.nome}`);
                break;
            }
        }

        if (!usuarioIdentificado) {
            return res.status(404).json({ error: 'Biometria não identificada.' });
        }

        // 2. Verificar registro aberto
        const [registroAberto] = await db.promise().query(
            `SELECT r.id, r.operacao_id, o.risco as risco_atual_nome 
             FROM ssma_saude_rotacao_registros r
             JOIN ssma_saude_rotacao_operacoes o ON r.operacao_id = o.id
             WHERE r.usuario_id = ? AND r.data_fim IS NULL`,
            [usuarioIdentificado.id]
        );

        // === VALIDAÇÃO DE REGRAS (CORRIGIDA) ===

        // Só valida se tiver registro aberto E for uma troca de operação
        if (registroAberto.length > 0 && parseInt(operacao_id) !== registroAberto[0].operacao_id) {

            const riscoOrigemNome = registroAberto[0].risco_atual_nome;

            // Busca dados da Operação de DESTINO
            const [opDestino] = await db.promise().query(
                "SELECT risco FROM ssma_saude_rotacao_operacoes WHERE id = ?",
                [operacao_id]
            );

            if (opDestino.length > 0) {
                const riscoDestinoNome = opDestino[0].risco;

                // Busca Regras do Risco de ORIGEM
                const [regraOrigem] = await db.promise().query(
                    "SELECT id, proximos_niveis FROM ssma_saude_rotacao_nivel_riscos WHERE risco = ?",
                    [riscoOrigemNome]
                );

                // Busca ID do Risco de DESTINO
                const [regraDestino] = await db.promise().query(
                    "SELECT id FROM ssma_saude_rotacao_nivel_riscos WHERE risco = ?",
                    [riscoDestinoNome]
                );

                console.log(`> [REGRA] Tentativa de Troca: ${riscoOrigemNome} -> ${riscoDestinoNome}`);

                if (regraOrigem.length > 0 && regraDestino.length > 0) {
                    // Parse seguro do JSON
                    let allowedIds = [];
                    try {
                        allowedIds = JSON.parse(regraOrigem[0].proximos_niveis || '[]');
                    } catch (e) { allowedIds = []; }

                    const idDestino = regraDestino[0].id;

                    console.log(`> [REGRA] IDs Permitidos saindo de ${riscoOrigemNome}: [${allowedIds.join(', ')}]`);
                    console.log(`> [REGRA] ID do Risco de Destino (${riscoDestinoNome}): ${idDestino}`);

                    // Verifica se o ID do destino está na lista de permitidos
                    // Converte tudo para String para evitar erro de tipo (int vs string)
                    const isAllowed = allowedIds.map(String).includes(String(idDestino));

                    if (!isAllowed) {
                        console.log("❌ [BLOQUEIO] Movimentação negada pela regra.");
                        return res.status(409).json({
                            error: 'Movimentação Não Permitida',
                            details: `Segurança: Não é permitido ir de '${riscoOrigemNome}' para '${riscoDestinoNome}'.`
                        });
                    } else {
                        console.log("✅ [SUCESSO] Movimentação permitida.");
                    }
                } else {
                    console.log("⚠️ [AVISO] Regras de risco não encontradas no banco para os nomes fornecidos. Liberando acesso.");
                }
            }
        }

        // 3. Executar Registro (Entrada/Saída/Troca)
        if (registroAberto.length > 0) {
            // Fecha anterior
            await db.promise().query("UPDATE ssma_saude_rotacao_registros SET data_fim = NOW(), status = 'Concluído' WHERE id = ?", [registroAberto[0].id]);

            if (parseInt(operacao_id) === registroAberto[0].operacao_id) {
                return res.json({ message: 'Saída registrada!', tipo: 'SAIDA', usuario_nome: usuarioIdentificado.nome });
            } else {
                // Abre nova (Troca)
                await db.promise().query(
                    "INSERT INTO ssma_saude_rotacao_registros (usuario_id, operacao_id, celula_id, data_inicio, status) VALUES (?, ?, ?, NOW(), 'Em Andamento')",
                    [usuarioIdentificado.id, operacao_id, celula_id]
                );
                return res.json({ message: 'Troca realizada!', tipo: 'TROCA', usuario_nome: usuarioIdentificado.nome });
            }
        } else {
            // Entrada Nova
            await db.promise().query(
                "INSERT INTO ssma_saude_rotacao_registros (usuario_id, operacao_id, celula_id, data_inicio, status) VALUES (?, ?, ?, NOW(), 'Em Andamento')",
                [usuarioIdentificado.id, operacao_id, celula_id]
            );
            return res.json({ message: 'Entrada registrada!', tipo: 'ENTRADA', usuario_nome: usuarioIdentificado.nome });
        }

    } catch (error) {
        console.error("Erro rotação:", error);
        return res.status(500).json({ error: 'Erro interno.', details: error.message });
    }
});

// ROTA: BUSCAR HISTÓRICO DE REGISTROS DE UM USUÁRIO ESPECÍFICO
app.get('/api/ssma/registros/usuario/:id', authenticateToken, async (req, res) => {
    const { id } = req.params;

    try {
        // Selecionamos as colunas puras. O driver do MySQL vai converter para Date object
        // e o res.json vai converter para ISO String (UTC) automaticamente.
        const query = `
            SELECT 
                r.id,
                r.data_inicio,
                r.data_fim,
                r.status,
                o.nome_operacao,
                o.risco,
                c.nome_celula,
                TIMESTAMPDIFF(MINUTE, r.data_inicio, r.data_fim) as duracao_minutos
            FROM ssma_saude_rotacao_registros r
            LEFT JOIN ssma_saude_rotacao_operacoes o ON r.operacao_id = o.id
            LEFT JOIN ssma_saude_rotacao_celulas c ON r.celula_id = c.id
            WHERE r.usuario_id = ?
            ORDER BY r.data_inicio DESC
            LIMIT 500
        `;

        const [rows] = await db.promise().query(query, [id]);
        res.json(rows);

    } catch (error) {
        console.error("Erro ao buscar relatório:", error);
        res.status(500).json({ error: 'Erro ao buscar histórico.' });
    }
});

// ROTA PARA MONITORAMENTO DE LIMITES EXCEDIDOS
// ROTA PARA MONITORAMENTO DE LIMITES EXCEDIDOS (CORRIGIDA)
// ROTA: MONITORAMENTO DE TEMPO EXCEDIDO
app.get('/api/ssma/monitoramento/excedidos', authenticateToken, async (req, res) => {
    try {
        const query = `
            SELECT 
                r.id,
                r.data_inicio,
                u.nome as nome_usuario,
                o.nome_operacao,
                o.foto_url as foto_operacao,
                nr.risco,
                nr.cor_hex,
                COALESCE(nr.qtd_horas, 0) as limite_horas,
                -- Usa LEFT JOIN, então trata nulos caso não tenha setor/célula
                COALESCE(s.nome_setor, 'Sem Setor') as nome_setor,
                COALESCE(c.nome_celula, 'Geral') as nome_celula,
                
                -- Cálculo dos minutos
                TIMESTAMPDIFF(MINUTE, r.data_inicio, NOW()) as minutos_decorridos

            FROM ssma_saude_rotacao_registros r
            JOIN ssma_saude_rotacao_usuarios u ON r.usuario_id = u.id
            JOIN ssma_saude_rotacao_operacoes o ON r.operacao_id = o.id
            
            -- Join com Risco (Obrigatório para saber o limite)
            JOIN ssma_saude_rotacao_nivel_riscos nr ON TRIM(o.risco) = TRIM(nr.risco)
            
            -- ALTERAÇÃO AQUI: LEFT JOIN para garantir que apareça mesmo sem célula vinculada
            LEFT JOIN ssma_saude_rotacao_celulas c ON r.celula_id = c.id
            LEFT JOIN ssma_saude_rotacao_setores s ON c.setor_id = s.id 
            -- Nota: Se a célula vem do registro, o setor vem da célula.
            -- Se preferir pegar o setor da operação, mude para: LEFT JOIN ssma_saude_rotacao_setores s ON o.setor_id = s.id

            WHERE 
                r.status = 'Em Andamento'
                AND r.data_fim IS NULL
                AND nr.qtd_horas > 0 -- Ignora riscos sem limite de tempo
                -- Apenas quem estourou o tempo
                AND TIMESTAMPDIFF(MINUTE, r.data_inicio, NOW()) > (nr.qtd_horas * 60)
            
            ORDER BY minutos_decorridos DESC
        `;

        const [rows] = await db.promise().query(query);
        res.json(rows);

    } catch (error) {
        console.error("Erro no monitoramento:", error);
        res.status(500).json({ error: 'Erro ao monitorar.' });
    }
});

/* ---------------------------------------------------------- Rotas Telas*/'config' /*-------------------------------------------------------------------*/

// ROTA POST: Cadastrar uma nova cor
app.post('/api/telas/cores', authenticateToken, (req, res) => {
    // <<< VALIDAÇÃO MODIFICADA: Apenas cod_cor é obrigatório >>>
    const { cod_cor } = req.body;

    if (!cod_cor) {
        return res.status(400).json({ error: 'O código da cor é obrigatório.' });
    }


    const query = 'INSERT INTO telas_gerenciar_cor (cod_cor) VALUES (?)';

    db.query(query, [cod_cor], (err, result) => {
        if (err) {
            if (err.code === 'ER_DUP_ENTRY') {
                return res.status(409).json({ error: 'Este código já está cadastrado.' });
            }
            console.error('Erro ao cadastrar cor:', err);
            return res.status(500).json({ error: 'Erro interno do servidor ao cadastrar cor.' });
        }
        res.status(201).json({ message: 'Cor cadastrada com sucesso!', id: result.insertId });
    });
});

// ROTA GET: Listar todas as cores cadastradas
app.get('/api/telas/cores', authenticateToken, (req, res) => {
    // <<< QUERY MODIFICADA: Seleciona apenas id e cod_cor >>>
    const query = 'SELECT id, cod_cor FROM telas_gerenciar_cor ORDER BY cod_cor ASC';

    db.query(query, (err, results) => {
        if (err) {
            console.error('Erro ao buscar cores:', err);
            return res.status(500).json({ error: 'Erro interno do servidor ao buscar cores.' });
        }
        res.status(200).json(results);
    });
});

// ROTA PUT: Atualizar uma cor pelo ID
app.put('/api/telas/cores/:id', authenticateToken, (req, res) => {
    const { id } = req.params;
    // <<< VALIDAÇÃO MODIFICADA: Apenas cod_cor é obrigatório >>>
    const { cod_cor } = req.body;

    if (!cod_cor) {
        return res.status(400).json({ error: 'O código da cor é obrigatório.' });
    }

    // <<< QUERY MODIFICADA: Apenas atualiza cod_cor >>>
    const query = 'UPDATE telas_gerenciar_cor SET cod_cor = ? WHERE id = ?';

    db.query(query, [cod_cor, id], (err, result) => {
        if (err) {
            if (err.code === 'ER_DUP_ENTRY') {
                return res.status(409).json({ error: 'Já existe este código de cor em uso.' });
            }
            console.error('Erro ao atualizar cor:', err);
            return res.status(500).json({ error: 'Erro interno do servidor ao atualizar cor.' });
        }
        if (result.affectedRows === 0) {
            return res.status(404).json({ error: 'Cor não encontrada.' });
        }
        res.status(200).json({ message: 'Cor atualizada com sucesso!' });
    });
});

// ROTA DELETE: Excluir uma cor pelo ID (MANTIDA)
app.delete('/api/telas/cores/:id', authenticateToken, (req, res) => {
    const { id } = req.params;

    const query = 'DELETE FROM telas_gerenciar_cor WHERE id = ?';

    db.query(query, [id], (err, result) => {
        if (err) {
            console.error('Erro ao excluir cor:', err);
            return res.status(500).json({ error: 'Erro interno do servidor ao excluir cor.' });
        }
        if (result.affectedRows === 0) {
            return res.status(404).json({ error: 'Cor não encontrada.' });
        }
        res.status(200).json({ message: 'Cor excluída com sucesso!' });
    });
});

// ROTA POST: Cadastrar um novo fio
app.post('/api/telas/fios', authenticateToken, (req, res) => {
    const { nome_fio, tipo_fio } = req.body;

    if (!nome_fio || !tipo_fio) {
        return res.status(400).json({ error: 'Nome e tipo de fio são obrigatórios.' });
    }

    const query = 'INSERT INTO telas_gerenciar_fios (nome_fio, tipo_fio) VALUES (?, ?)';

    db.query(query, [nome_fio, tipo_fio], (err, result) => {
        if (err) {
            if (err.code === 'ER_DUP_ENTRY') {
                return res.status(409).json({ error: 'Este fio já está cadastrado.' });
            }
            console.error('Erro ao cadastrar fio:', err);
            return res.status(500).json({ error: 'Erro interno do servidor ao cadastrar fio.' });
        }
        res.status(201).json({ message: 'Fio cadastrado com sucesso!', id: result.insertId });
    });
});

// ROTA GET: Listar todos os fios cadastrados
app.get('/api/telas/fios', authenticateToken, (req, res) => {
    const query = 'SELECT id, nome_fio, tipo_fio FROM telas_gerenciar_fios ORDER BY nome_fio ASC';

    db.query(query, (err, results) => {
        if (err) {
            console.error('Erro ao buscar fios:', err);
            return res.status(500).json({ error: 'Erro interno do servidor ao buscar fios.' });
        }
        res.status(200).json(results);
    });
});

// ROTA PUT: Atualizar um fio pelo ID
app.put('/api/telas/fios/:id', authenticateToken, (req, res) => {
    const { id } = req.params;
    const { nome_fio, tipo_fio } = req.body;

    if (!nome_fio || !tipo_fio) {
        return res.status(400).json({ error: 'Nome e tipo de fio são obrigatórios.' });
    }

    const query = 'UPDATE telas_gerenciar_fios SET nome_fio = ?, tipo_fio = ? WHERE id = ?';

    db.query(query, [nome_fio, tipo_fio, id], (err, result) => {
        if (err) {
            if (err.code === 'ER_DUP_ENTRY') {
                return res.status(409).json({ error: 'Já existe um fio com este nome.' });
            }
            console.error('Erro ao atualizar fio:', err);
            return res.status(500).json({ error: 'Erro interno do servidor ao atualizar fio.' });
        }
        if (result.affectedRows === 0) {
            return res.status(404).json({ error: 'Fio não encontrado.' });
        }
        res.status(200).json({ message: 'Fio atualizado com sucesso!' });
    });
});

// ROTA DELETE: Excluir um fio pelo ID
app.delete('/api/telas/fios/:id', authenticateToken, (req, res) => {
    const { id } = req.params;

    const query = 'DELETE FROM telas_gerenciar_fios WHERE id = ?';

    db.query(query, [id], (err, result) => {
        if (err) {
            console.error('Erro ao excluir fio:', err);
            return res.status(500).json({ error: 'Erro interno do servidor ao excluir fio.' });
        }
        if (result.affectedRows === 0) {
            return res.status(404).json({ error: 'Fio não encontrado.' });
        }
        res.status(200).json({ message: 'Fio excluído com sucesso!' });
    });
});

// ROTA POST: Cadastrar uma nova marca com foto
app.post('/api/telas/marcas', authenticateToken, uploadMarca.single('foto'), (req, res) => {
    const { nome_marca } = req.body;
    const foto_url = req.file ? `uploads/marca_fotos/${req.file.filename}` : null;

    if (!nome_marca) {
        return res.status(400).json({ error: 'O nome da marca é obrigatório.' });
    }

    const query = 'INSERT INTO telas_gerenciar_marcas (nome_marca, foto_url) VALUES (?, ?)';
    db.query(query, [nome_marca, foto_url], (err, result) => {
        if (err) {
            if (err.code === 'ER_DUP_ENTRY') {
                return res.status(409).json({ error: 'Esta marca já está cadastrada.' });
            }
            console.error('Erro ao cadastrar marca:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        res.status(201).json({ message: 'Marca cadastrada com sucesso!', id: result.insertId });
    });
});

// ROTA GET: Listar todas as marcas com suas fotos
app.get('/api/telas/marcas', authenticateToken, (req, res) => {
    const query = 'SELECT id, nome_marca, foto_url FROM telas_gerenciar_marcas ORDER BY nome_marca ASC';
    db.query(query, (err, results) => {
        if (err) {
            console.error('Erro ao buscar marcas:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        res.status(200).json(results);
    });
});

// ROTA PUT: Atualizar uma marca e sua foto
app.put('/api/telas/marcas/:id', authenticateToken, uploadMarca.single('foto'), (req, res) => {
    const { id } = req.params;
    const { nome_marca, remover_foto } = req.body;

    if (!nome_marca) {
        return res.status(400).json({ error: 'O nome da marca é obrigatório.' });
    }

    const findOldQuery = 'SELECT foto_url FROM telas_gerenciar_marcas WHERE id = ?';
    db.query(findOldQuery, [id], (err, results) => {
        if (err || results.length === 0) {
            return res.status(404).json({ error: 'Marca não encontrada.' });
        }

        const oldFotoUrl = results[0].foto_url;
        let newFotoUrl = oldFotoUrl;

        if (req.file) { // Nova foto
            newFotoUrl = `uploads/marca_fotos/${req.file.filename}`;
            if (oldFotoUrl && fs.existsSync(path.join(__dirname, oldFotoUrl))) {
                fs.unlinkSync(path.join(__dirname, oldFotoUrl));
            }
        } else if (remover_foto === 'true') { // Remoção
            newFotoUrl = null;
            if (oldFotoUrl && fs.existsSync(path.join(__dirname, oldFotoUrl))) {
                fs.unlinkSync(path.join(__dirname, oldFotoUrl));
            }
        }

        const updateQuery = 'UPDATE telas_gerenciar_marcas SET nome_marca = ?, foto_url = ? WHERE id = ?';
        db.query(updateQuery, [nome_marca, newFotoUrl, id], (updateErr, result) => {
            if (updateErr) {
                if (updateErr.code === 'ER_DUP_ENTRY') {
                    return res.status(409).json({ error: 'Já existe uma marca com este nome.' });
                }
                return res.status(500).json({ error: 'Erro interno do servidor ao atualizar.' });
            }
            res.status(200).json({ message: 'Marca atualizada com sucesso!' });
        });
    });
});

// ROTA DELETE: Excluir uma marca e sua foto
app.delete('/api/telas/marcas/:id', authenticateToken, (req, res) => {
    const { id } = req.params;

    const findQuery = 'SELECT foto_url FROM telas_gerenciar_marcas WHERE id = ?';
    db.query(findQuery, [id], (err, results) => {
        if (err || results.length === 0) {
            return res.status(404).json({ error: 'Marca não encontrada.' });
        }

        const fotoUrl = results[0].foto_url;
        const deleteQuery = 'DELETE FROM telas_gerenciar_marcas WHERE id = ?';
        db.query(deleteQuery, [id], (deleteErr, result) => {
            if (deleteErr) {
                return res.status(500).json({ error: 'Erro ao excluir do banco de dados.' });
            }
            if (fotoUrl && fs.existsSync(path.join(__dirname, fotoUrl))) {
                fs.unlinkSync(path.join(__dirname, fotoUrl));
            }
            res.status(200).json({ message: 'Marca excluída com sucesso!' });
        });
    });
});

// ROTA POST: Cadastrar um novo modelo com foto
app.post('/api/telas/modelos', authenticateToken, uploadModelo.single('foto'), (req, res) => {
    const { nome_modelo, id_marca } = req.body;
    const foto_url = req.file ? `uploads/modelo_fotos/${req.file.filename}` : null;

    if (!nome_modelo || !id_marca) {
        return res.status(400).json({ error: 'Nome do modelo e ID da marca são obrigatórios.' });
    }

    db.query('SELECT 1 FROM telas_gerenciar_marcas WHERE id = ?', [id_marca], (err, resultsMarca) => {
        if (err || resultsMarca.length === 0) {
            return res.status(404).json({ error: 'Marca não encontrada.' });
        }

        const query = 'INSERT INTO telas_gerenciar_modelos (nome_modelo, id_marca, foto_url) VALUES (?, ?, ?)';
        db.query(query, [nome_modelo, id_marca, foto_url], (err, result) => {
            if (err) {
                if (err.code === 'ER_DUP_ENTRY') {
                    return res.status(409).json({ error: 'Este modelo já está cadastrado para esta marca.' });
                }
                console.error('Erro ao cadastrar modelo:', err);
                return res.status(500).json({ error: 'Erro interno do servidor.' });
            }
            res.status(201).json({ message: 'Modelo cadastrado com sucesso!', id: result.insertId });
        });
    });
});

// ROTA GET: Listar todos os modelos com suas fotos
app.get('/api/telas/modelos', authenticateToken, (req, res) => {
    const { marca_id } = req.query;

    let query = `
        SELECT 
            m.id, 
            m.nome_modelo, 
            m.id_marca,
            m.foto_url,
            t.nome_marca
        FROM telas_gerenciar_modelos m
        JOIN telas_gerenciar_marcas t ON m.id_marca = t.id
        WHERE 1=1
    `;
    const params = [];

    if (marca_id) {
        query += ' AND m.id_marca = ?';
        params.push(marca_id);
    }

    query += ' ORDER BY t.nome_marca, m.nome_modelo ASC';

    db.query(query, params, (err, results) => {
        if (err) {
            console.error('Erro ao buscar modelos:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        res.status(200).json(results);
    });
});

// ROTA PUT: Atualizar um modelo e sua foto
app.put('/api/telas/modelos/:id', authenticateToken, uploadModelo.single('foto'), (req, res) => {
    const { id } = req.params;
    const { nome_modelo, id_marca, remover_foto } = req.body;

    if (!nome_modelo || !id_marca) {
        return res.status(400).json({ error: 'Nome do modelo e ID da marca são obrigatórios.' });
    }

    const findOldQuery = 'SELECT foto_url FROM telas_gerenciar_modelos WHERE id = ?';
    db.query(findOldQuery, [id], (err, results) => {
        if (err || results.length === 0) {
            return res.status(404).json({ error: 'Modelo não encontrado.' });
        }

        const oldFotoUrl = results[0].foto_url;
        let newFotoUrl = oldFotoUrl;

        if (req.file) { // Nova foto enviada
            newFotoUrl = `uploads/modelo_fotos/${req.file.filename}`;
            if (oldFotoUrl && fs.existsSync(path.join(__dirname, oldFotoUrl))) {
                fs.unlinkSync(path.join(__dirname, oldFotoUrl));
            }
        } else if (remover_foto === 'true') { // Pedido para remover a foto
            newFotoUrl = null;
            if (oldFotoUrl && fs.existsSync(path.join(__dirname, oldFotoUrl))) {
                fs.unlinkSync(path.join(__dirname, oldFotoUrl));
            }
        }

        const updateQuery = 'UPDATE telas_gerenciar_modelos SET nome_modelo = ?, id_marca = ?, foto_url = ? WHERE id = ?';
        db.query(updateQuery, [nome_modelo, id_marca, newFotoUrl, id], (updateErr, result) => {
            if (updateErr) {
                if (updateErr.code === 'ER_DUP_ENTRY') {
                    return res.status(409).json({ error: 'Já existe um modelo com este nome para a marca selecionada.' });
                }
                return res.status(500).json({ error: 'Erro interno do servidor ao atualizar.' });
            }
            res.status(200).json({ message: 'Modelo atualizado com sucesso!' });
        });
    });
});

// ROTA DELETE: Excluir um modelo e sua foto
app.delete('/api/telas/modelos/:id', authenticateToken, (req, res) => {
    const { id } = req.params;

    const findQuery = 'SELECT foto_url FROM telas_gerenciar_modelos WHERE id = ?';
    db.query(findQuery, [id], (err, results) => {
        if (err || results.length === 0) {
            return res.status(404).json({ error: 'Modelo não encontrado.' });
        }

        const fotoUrl = results[0].foto_url;
        const deleteQuery = 'DELETE FROM telas_gerenciar_modelos WHERE id = ?';
        db.query(deleteQuery, [id], (deleteErr, result) => {
            if (deleteErr) {
                return res.status(500).json({ error: 'Erro ao excluir do banco de dados.' });
            }
            if (fotoUrl && fs.existsSync(path.join(__dirname, fotoUrl))) {
                fs.unlinkSync(path.join(__dirname, fotoUrl));
            }
            res.status(200).json({ message: 'Modelo excluído com sucesso!' });
        });
    });
});

// ROTA POST: Cadastrar um novo código de numeração
app.post('/api/telas/numeracao', authenticateToken, (req, res) => {
    // <<< ALTERAÇÃO: Revertido para aceitar apenas codigo_numeracao >>>
    const { codigo_numeracao } = req.body;

    if (!codigo_numeracao) {
        return res.status(400).json({ error: 'O código de numeração é obrigatório.' });
    }

    const query = 'INSERT INTO telas_gerenciar_numeracao (codigo_numeracao) VALUES (?)';

    db.query(query, [codigo_numeracao], (err, result) => {
        if (err) {
            if (err.code === 'ER_DUP_ENTRY') {
                // <<< ALTERAÇÃO: Mensagem de erro genérica >>>
                return res.status(409).json({ error: 'Este código de numeração já está cadastrado.' });
            }
            console.error('Erro ao cadastrar numeração:', err);
            return res.status(500).json({ error: 'Erro interno do servidor ao cadastrar numeração.' });
        }
        res.status(201).json({ message: 'Numeração cadastrada com sucesso!', id: result.insertId });
    });
});

// ROTA GET: Listar todos os códigos de numeração (AGORA SEM FILTRO)
app.get('/api/telas/numeracao', authenticateToken, (req, res) => {
    // <<< ALTERAÇÃO: Remove a dependência de id_modelo e id_sexo >>>
    const query = `
        SELECT id, codigo_numeracao 
        FROM telas_gerenciar_numeracao 
        ORDER BY codigo_numeracao ASC
    `;

    db.query(query, [], (err, results) => { // Parâmetros removidos
        if (err) {
            console.error('Erro ao buscar numerações:', err);
            return res.status(500).json({ error: 'Erro interno do servidor ao buscar numerações.' });
        }
        res.status(200).json(results);
    });
});

// ROTA PUT: Atualizar um código de numeração pelo ID
app.put('/api/telas/numeracao/:id', authenticateToken, (req, res) => {
    const { id } = req.params;
    // <<< ALTERAÇÃO: Revertido para aceitar apenas codigo_numeracao >>>
    const { codigo_numeracao } = req.body;

    if (!codigo_numeracao) {
        return res.status(400).json({ error: 'O código de numeração é obrigatório.' });
    }

    const query = 'UPDATE telas_gerenciar_numeracao SET codigo_numeracao = ? WHERE id = ?';

    db.query(query, [codigo_numeracao, id], (err, result) => {
        if (err) {
            if (err.code === 'ER_DUP_ENTRY') {
                // <<< ALTERAÇÃO: Mensagem de erro genérica >>>
                return res.status(409).json({ error: 'Já existe este código de numeração.' });
            }
            console.error('Erro ao atualizar numeração:', err);
            return res.status(500).json({ error: 'Erro interno do servidor ao atualizar numeração.' });
        }
        if (result.affectedRows === 0) {
            return res.status(404).json({ error: 'Numeração não encontrada.' });
        }
        res.status(200).json({ message: 'Numeração atualizada com sucesso!' });
    });
});

// ROTA DELETE: Excluir um código de numeração pelo ID
app.delete('/api/telas/numeracao/:id', authenticateToken, (req, res) => {
    // ... (Esta rota não precisou de alterações)
    const { id } = req.params;

    const query = 'DELETE FROM telas_gerenciar_numeracao WHERE id = ?';

    db.query(query, [id], (err, result) => {
        if (err) {
            console.error('Erro ao excluir numeração:', err);
            return res.status(500).json({ error: 'Erro interno do servidor ao excluir numeração.' });
        }
        if (result.affectedRows === 0) {
            return res.status(404).json({ error: 'Numeração não encontrada.' });
        }
        res.status(200).json({ message: 'Numeração excluída com sucesso!' });
    });
});

// ROTA POST: Cadastrar uma nova gáspea com foto
app.post('/api/telas/gaspeas', authenticateToken, uploadGaspea.single('foto'), (req, res) => {
    const { codigo_gaspea } = req.body;
    const foto_url = req.file ? `uploads/gaspea_fotos/${req.file.filename}` : null;

    if (!codigo_gaspea) {
        return res.status(400).json({ error: 'O código da gáspea é obrigatório.' });
    }

    const query = 'INSERT INTO telas_gerenciar_gaspea (codigo_gaspea, foto_url) VALUES (?, ?)';
    db.query(query, [codigo_gaspea, foto_url], (err, result) => {
        if (err) {
            if (err.code === 'ER_DUP_ENTRY') {
                return res.status(409).json({ error: 'Este código de gáspea já está cadastrado.' });
            }
            console.error('Erro ao cadastrar gáspea:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        res.status(201).json({ message: 'Gáspea cadastrada com sucesso!', id: result.insertId });
    });
});

// ROTA GET: Listar todas as gáspeas com suas fotos
app.get('/api/telas/gaspeas', authenticateToken, (req, res) => {
    const query = 'SELECT id, codigo_gaspea, foto_url FROM telas_gerenciar_gaspea ORDER BY codigo_gaspea ASC';
    db.query(query, (err, results) => {
        if (err) {
            console.error('Erro ao buscar gáspeas:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        res.status(200).json(results);
    });
});

// ROTA PUT: Atualizar uma gáspea e sua foto
app.put('/api/telas/gaspeas/:id', authenticateToken, uploadGaspea.single('foto'), (req, res) => {
    const { id } = req.params;
    const { codigo_gaspea, remover_foto } = req.body;

    if (!codigo_gaspea) {
        return res.status(400).json({ error: 'O código da gáspea é obrigatório.' });
    }

    // Busca o caminho da foto antiga para poder deletá-la se necessário
    const findOldQuery = 'SELECT foto_url FROM telas_gerenciar_gaspea WHERE id = ?';
    db.query(findOldQuery, [id], (err, results) => {
        if (err) { return res.status(500).json({ error: 'Erro ao buscar dados antigos.' }); }
        if (results.length === 0) { return res.status(404).json({ error: 'Gáspea não encontrada.' }); }

        const oldFotoUrl = results[0].foto_url;
        let newFotoUrl = oldFotoUrl;

        if (req.file) { // Se uma nova foto foi enviada
            newFotoUrl = `uploads/gaspea_fotos/${req.file.filename}`;
            if (oldFotoUrl && fs.existsSync(path.join(__dirname, oldFotoUrl))) {
                fs.unlinkSync(path.join(__dirname, oldFotoUrl)); // Deleta a foto antiga
            }
        } else if (remover_foto === 'true') { // Se a foto foi removida no app
            newFotoUrl = null;
            if (oldFotoUrl && fs.existsSync(path.join(__dirname, oldFotoUrl))) {
                fs.unlinkSync(path.join(__dirname, oldFotoUrl)); // Deleta a foto antiga
            }
        }

        const updateQuery = 'UPDATE telas_gerenciar_gaspea SET codigo_gaspea = ?, foto_url = ? WHERE id = ?';
        db.query(updateQuery, [codigo_gaspea, newFotoUrl, id], (updateErr, result) => {
            if (updateErr) {
                if (updateErr.code === 'ER_DUP_ENTRY') {
                    return res.status(409).json({ error: 'Já existe este código de gáspea.' });
                }
                return res.status(500).json({ error: 'Erro interno do servidor ao atualizar.' });
            }
            res.status(200).json({ message: 'Gáspea atualizada com sucesso!' });
        });
    });
});

// ROTA DELETE: Excluir uma gáspea e sua foto
app.delete('/api/telas/gaspeas/:id', authenticateToken, (req, res) => {
    const { id } = req.params;

    // Primeiro, busca para pegar o caminho da foto
    const findQuery = 'SELECT foto_url FROM telas_gerenciar_gaspea WHERE id = ?';
    db.query(findQuery, [id], (err, results) => {
        if (err) { return res.status(500).json({ error: 'Erro ao buscar gáspea.' }); }
        if (results.length === 0) { return res.status(404).json({ error: 'Gáspea não encontrada.' }); }

        const fotoUrl = results[0].foto_url;

        // Deleta o registro do banco de dados
        const deleteQuery = 'DELETE FROM telas_gerenciar_gaspea WHERE id = ?';
        db.query(deleteQuery, [id], (deleteErr, result) => {
            if (deleteErr) { return res.status(500).json({ error: 'Erro ao excluir do banco de dados.' }); }

            // Se a exclusão do DB foi bem-sucedida, deleta o arquivo da foto
            if (fotoUrl && fs.existsSync(path.join(__dirname, fotoUrl))) {
                fs.unlinkSync(path.join(__dirname, fotoUrl));
            }

            res.status(200).json({ message: 'Gáspea excluída com sucesso!' });
        });
    });
});

// ROTA POST: Cadastrar um novo sexo/gênero com foto
app.post('/api/telas/sexo', authenticateToken, uploadSexo.single('foto'), (req, res) => {
    const { nome_sexo } = req.body;
    const foto_url = req.file ? `uploads/sexo_fotos/${req.file.filename}` : null;

    if (!nome_sexo) {
        return res.status(400).json({ error: 'O nome do sexo/gênero é obrigatório.' });
    }

    const query = 'INSERT INTO telas_gerenciar_sexo (nome_sexo, foto_url) VALUES (?, ?)';
    db.query(query, [nome_sexo, foto_url], (err, result) => {
        if (err) {
            if (err.code === 'ER_DUP_ENTRY') {
                return res.status(409).json({ error: 'Este nome já está cadastrado.' });
            }
            console.error('Erro ao cadastrar sexo/gênero:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        res.status(201).json({ message: 'Opção cadastrada com sucesso!', id: result.insertId });
    });
});

// ROTA GET: Listar todos os sexos/gêneros
app.get('/api/telas/sexo', authenticateToken, (req, res) => {
    const query = 'SELECT id, nome_sexo, foto_url FROM telas_gerenciar_sexo ORDER BY nome_sexo ASC';
    db.query(query, (err, results) => {
        if (err) {
            console.error('Erro ao buscar sexos/gêneros:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        res.status(200).json(results);
    });
});

// ROTA PUT: Atualizar um sexo/gênero pelo ID
app.put('/api/telas/sexo/:id', authenticateToken, uploadSexo.single('foto'), (req, res) => {
    const { id } = req.params;
    const { nome_sexo, remover_foto } = req.body;

    if (!nome_sexo) {
        return res.status(400).json({ error: 'O nome do sexo/gênero é obrigatório.' });
    }

    const findOldQuery = 'SELECT foto_url FROM telas_gerenciar_sexo WHERE id = ?';
    db.query(findOldQuery, [id], (err, results) => {
        if (err || results.length === 0) {
            return res.status(404).json({ error: 'Registro não encontrado.' });
        }

        const oldFotoUrl = results[0].foto_url;
        let newFotoUrl = oldFotoUrl;

        if (req.file) { // Se uma nova foto foi enviada
            newFotoUrl = `uploads/sexo_fotos/${req.file.filename}`;
            if (oldFotoUrl && fs.existsSync(path.join(__dirname, oldFotoUrl))) {
                fs.unlinkSync(path.join(__dirname, oldFotoUrl));
            }
        } else if (remover_foto === 'true') { // Se a remoção foi solicitada
            newFotoUrl = null;
            if (oldFotoUrl && fs.existsSync(path.join(__dirname, oldFotoUrl))) {
                fs.unlinkSync(path.join(__dirname, oldFotoUrl));
            }
        }

        const updateQuery = 'UPDATE telas_gerenciar_sexo SET nome_sexo = ?, foto_url = ? WHERE id = ?';
        db.query(updateQuery, [nome_sexo, newFotoUrl, id], (updateErr, result) => {
            if (updateErr) {
                if (updateErr.code === 'ER_DUP_ENTRY') {
                    return res.status(409).json({ error: 'Este nome já está em uso.' });
                }
                return res.status(500).json({ error: 'Erro interno do servidor ao atualizar.' });
            }
            res.status(200).json({ message: 'Registro atualizado com sucesso!' });
        });
    });
});

// ROTA DELETE: Excluir um sexo/gênero pelo ID
app.delete('/api/telas/sexo/:id', authenticateToken, (req, res) => {
    const { id } = req.params;

    const findQuery = 'SELECT foto_url FROM telas_gerenciar_sexo WHERE id = ?';
    db.query(findQuery, [id], (err, results) => {
        if (err || results.length === 0) {
            return res.status(404).json({ error: 'Registro não encontrado.' });
        }

        const fotoUrl = results[0].foto_url;
        const deleteQuery = 'DELETE FROM telas_gerenciar_sexo WHERE id = ?';
        db.query(deleteQuery, [id], (deleteErr, result) => {
            if (deleteErr) {
                return res.status(500).json({ error: 'Erro ao excluir do banco de dados.' });
            }
            if (fotoUrl && fs.existsSync(path.join(__dirname, fotoUrl))) {
                fs.unlinkSync(path.join(__dirname, fotoUrl));
            }
            res.status(200).json({ message: 'Registro excluído com sucesso!' });
        });
    });
});


/* ---------------------------------------------------------- Rotas Telas*/'telas' /*-------------------------------------------------------------------*/

app.post('/api/telas/modelos/cadastrar-completo', authenticateToken, (req, res) => {
    const {
        id_modelo,
        id_marca,
        id_cor,
        id_fio,
        id_gaspea,
        id_sexo,
        id_numeracao
    } = req.body;

    if (!id_marca || !id_modelo || !id_cor || !id_fio || !id_gaspea || !id_sexo || !id_numeracao) {
        return res.status(400).json({ error: 'Todos os campos de vinculação são obrigatórios.' });
    }

    // Referencia removida do INSERT
    const query = `
        INSERT INTO telas_modelos_principais 
        (id_marca, id_modelo, id_cor, id_fio, id_gaspea, id_sexo, id_numeracao) 
        VALUES (?, ?, ?, ?, ?, ?, ?)
    `;

    const values = [
        id_marca,
        id_modelo,
        id_cor,
        id_fio,
        id_gaspea,
        id_sexo,
        id_numeracao
    ];

    db.query(query, values, (err, result) => {
        if (err) {
            // A verificação de DUP_ENTRY agora deve ser baseada nos IDs combinados,
            // ou se for uma Referência de outra tabela que não está mais sendo usada.
            console.error('Erro ao cadastrar modelo completo:', err);
            return res.status(500).json({ error: 'Erro interno do servidor ao salvar o modelo completo.' });
        }

        // Retorna o ID (que é o novo código sequencial)
        const novoId = result.insertId;

        res.status(201).json({
            message: 'Modelo cadastrado com sucesso!',
            id: novoId,
            referencia: String(novoId).padStart(5, '0') // Usando o ID como Referência Formatada
        });
    });
});

// ROTA GET: Listar todos os modelos cadastrados (CORRIGIDA)
app.get('/api/telas/modelos/listar', authenticateToken, (req, res) => {
    const query = `
        SELECT 
            tmp.id,
            tg_marca.nome_marca,
            tg_modelo.nome_modelo,
            tg_modelo.foto_url AS modelo_foto_url,
            tg_gaspea.codigo_gaspea,
            tg_gaspea.foto_url AS gaspea_foto_url,
            tg_fio.nome_fio,
            tg_num.codigo_numeracao,
            tg_cor.cod_cor,
            tg_sexo.nome_sexo,
            tmp.numero_tela
        FROM 
            telas_modelos_principais tmp
        LEFT JOIN
            telas_gerenciar_marcas tg_marca ON tmp.id_marca = tg_marca.id
        LEFT JOIN
            telas_gerenciar_modelos tg_modelo ON tmp.id_modelo = tg_modelo.id
        LEFT JOIN
            telas_gerenciar_gaspea tg_gaspea ON tmp.id_gaspea = tg_gaspea.id
        LEFT JOIN
            telas_gerenciar_fios tg_fio ON tmp.id_fio = tg_fio.id
        LEFT JOIN
            telas_gerenciar_numeracao tg_num ON tmp.id_numeracao = tg_num.id
        LEFT JOIN
            telas_gerenciar_cor tg_cor ON tmp.id_cor = tg_cor.id 
        LEFT JOIN
            telas_gerenciar_sexo tg_sexo ON tmp.id_sexo = tg_sexo.id
        ORDER BY
            tmp.id DESC
    `;

    db.query(query, (err, results) => {
        if (err) {
            console.error('Erro ao buscar lista de modelos cadastrados:', err);
            return res.status(500).json({ error: 'Erro interno do servidor ao buscar modelos.' });
        }
        res.status(200).json(results);
    });
});

// ROTA GET: Buscar um modelo principal por ID (para preencher o formulário de edição)
app.get('/api/telas/modelos/principais/:id', authenticateToken, (req, res) => {
    const { id } = req.params;
    const query = 'SELECT * FROM telas_modelos_principais WHERE id = ?';
    db.query(query, [id], (err, results) => {
        if (err) {
            console.error('Erro ao buscar modelo principal por ID:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        if (results.length === 0) {
            return res.status(404).json({ error: 'Modelo não encontrado.' });
        }
        res.status(200).json(results[0]);
    });
});

// ROTA PUT: Atualizar um modelo principal por ID
app.put('/api/telas/modelos/principais/:id', authenticateToken, (req, res) => {
    const { id } = req.params;
    const {
        id_modelo, id_marca, id_cor, id_fio, id_gaspea, id_sexo, id_numeracao
    } = req.body;

    if (!id_marca || !id_modelo || !id_cor || !id_fio || !id_gaspea || !id_sexo || !id_numeracao) {
        return res.status(400).json({ error: 'Todos os campos de vinculação são obrigatórios.' });
    }

    const query = `
        UPDATE telas_modelos_principais SET
            id_marca = ?, id_modelo = ?, id_cor = ?, id_fio = ?, id_gaspea = ?, id_sexo = ?, id_numeracao = ?
        WHERE id = ?
    `;
    const values = [id_marca, id_modelo, id_cor, id_fio, id_gaspea, id_sexo, id_numeracao, id];

    db.query(query, values, (err, result) => {
        if (err) {
            console.error('Erro ao atualizar modelo completo:', err);
            return res.status(500).json({ error: 'Erro interno do servidor ao atualizar o modelo.' });
        }
        if (result.affectedRows === 0) {
            return res.status(404).json({ error: 'Modelo não encontrado para atualização.' });
        }
        res.status(200).json({ message: 'Modelo atualizado com sucesso!' });
    });
});

// ROTA DELETE: Excluir um modelo principal por ID
app.delete('/api/telas/modelos/principais/:id', authenticateToken, (req, res) => {
    const { id } = req.params;
    const query = 'DELETE FROM telas_modelos_principais WHERE id = ?';
    db.query(query, [id], (err, result) => {
        if (err) {
            console.error('Erro ao excluir modelo principal:', err);
            return res.status(500).json({ error: 'Erro interno do servidor ao excluir.' });
        }
        if (result.affectedRows === 0) {
            return res.status(404).json({ error: 'Modelo não encontrado para exclusão.' });
        }
        res.status(200).json({ message: 'Modelo excluído com sucesso!' });
    });
});

// ROTA PUT: Registrar a baixa de uma tela (muda o status para Estragada) (AGORA COM LOG)
app.put('/api/telas/solicitacoes/:id/baixa', authenticateToken, async (req, res) => {
    const { id } = req.params;
    const { numero_arco, motivo_baixa } = req.body;
    const alterado_por_id = req.user.id; // Pega o ID do usuário logado
    const dataBaixa = new Date();

    let connection;
    try {
        connection = await db.promise().getConnection();
        await connection.beginTransaction();

        // 1. Verificar o status atual
        const [rows] = await connection.query("SELECT status FROM telas_solicitacoes WHERE id = ? AND status = 'Em Uso'", [id]);
        if (rows.length === 0) {
            await connection.rollback();
            connection.release();
            return res.status(404).json({ error: 'Tela não encontrada ou não está com status "Em Uso".' });
        }
        const statusAnterior = rows[0].status; // 'Em Uso'

        // 2. Atualizar a tabela principal
        const updateQuery = `
            UPDATE telas_solicitacoes
            SET
                status = 'Estragada',
                data_baixa = ?,
                numero_arco = ?,
                motivo_baixa = ?,
                data_hora_ultima_edicao = NOW()
            WHERE id = ?;
        `;
        await connection.query(updateQuery, [dataBaixa, numero_arco, motivo_baixa || null, id]);

        // 3. Inserir o registro de log
        const logQuery = `
            INSERT INTO telas_solicitacoes_historico
            (solicitacao_id, status_anterior, status_novo, alterado_por_id, motivo)
            VALUES (?, ?, ?, ?, ?)
        `;
        await connection.query(logQuery, [id, statusAnterior, 'Estragada', alterado_por_id, motivo_baixa || null]);

        // 4. Finalizar
        await connection.commit();
        connection.release();

        broadcast(JSON.stringify({ type: 'TELAS_UPDATE' }));
        res.status(200).json({ message: 'Baixa da tela registrada com sucesso!' });

    } catch (err) {
        if (connection) await connection.rollback();
        if (connection) connection.release();
        console.error('Erro ao registrar baixa da tela:', err);
        return res.status(500).json({ error: 'Erro interno do servidor ao registrar a baixa.' });
    }
});

// ROTA POST: Cadastrar uma nova célula
app.post('/api/telas/celulas', authenticateToken, (req, res) => {
    const { nome_celula } = req.body;

    if (!nome_celula) {
        return res.status(400).json({ error: 'O nome da célula é obrigatório.' });
    }

    const query = 'INSERT INTO telas_gerenciar_celula (nome_celula) VALUES (?)';

    db.query(query, [nome_celula], (err, result) => {
        if (err) {
            if (err.code === 'ER_DUP_ENTRY') {
                return res.status(409).json({ error: 'Esta célula já está cadastrada.' });
            }
            console.error('Erro ao cadastrar célula:', err);
            return res.status(500).json({ error: 'Erro interno do servidor ao cadastrar célula.' });
        }
        res.status(201).json({ message: 'Célula cadastrada com sucesso!', id: result.insertId });
    });
});

// ROTA GET: Listar todas as células
app.get('/api/telas/celulas', authenticateToken, (req, res) => {
    const query = 'SELECT id, nome_celula FROM telas_gerenciar_celula ORDER BY nome_celula ASC';

    db.query(query, (err, results) => {
        if (err) {
            console.error('Erro ao buscar células:', err);
            return res.status(500).json({ error: 'Erro interno do servidor ao buscar células.' });
        }
        res.status(200).json(results);
    });
});

// ROTA PUT: Atualizar uma célula pelo ID
app.put('/api/telas/celulas/:id', authenticateToken, (req, res) => {
    const { id } = req.params;
    const { nome_celula } = req.body;

    if (!nome_celula) {
        return res.status(400).json({ error: 'O nome da célula é obrigatório.' });
    }

    const query = 'UPDATE telas_gerenciar_celula SET nome_celula = ? WHERE id = ?';

    db.query(query, [nome_celula, id], (err, result) => {
        if (err) {
            if (err.code === 'ER_DUP_ENTRY') {
                return res.status(409).json({ error: 'Este nome de célula já está em uso.' });
            }
            console.error('Erro ao atualizar célula:', err);
            return res.status(500).json({ error: 'Erro interno do servidor ao atualizar célula.' });
        }
        if (result.affectedRows === 0) {
            return res.status(404).json({ error: 'Célula não encontrada.' });
        }
        res.status(200).json({ message: 'Célula atualizada com sucesso!' });
    });
});

// ROTA DELETE: Excluir uma célula pelo ID
app.delete('/api/telas/celulas/:id', authenticateToken, (req, res) => {
    const { id } = req.params;

    const query = 'DELETE FROM telas_gerenciar_celula WHERE id = ?';

    db.query(query, [id], (err, result) => {
        if (err) {
            // Se houver um erro de chave estrangeira, informa o usuário.
            if (err.code === 'ER_ROW_IS_REFERENCED_2') {
                return res.status(400).json({ error: 'Não é possível excluir: esta célula está em uso em algum cadastro.' });
            }
            console.error('Erro ao excluir célula:', err);
            return res.status(500).json({ error: 'Erro interno do servidor ao excluir célula.' });
        }
        if (result.affectedRows === 0) {
            return res.status(404).json({ error: 'Célula não encontrada.' });
        }
        res.status(200).json({ message: 'Célula excluída com sucesso!' });
    });
});

// ROTA GET: Listar solicitações (para 'gravar_tela_page.dart')
app.get('/api/telas/solicitacoes', authenticateToken, (req, res) => {
    const query = `
        SELECT 
            s.id, s.status, 
            
            DATE_FORMAT(s.data_solicitacao, '%Y-%m-%dT%H:%i:%s') AS data_solicitacao,
            DATE_FORMAT(s.data_gravacao, '%Y-%m-%dT%H:%i:%s') AS data_gravacao,
            DATE_FORMAT(s.data_hora_ultima_edicao, '%Y-%m-%dT%H:%i:%s') AS data_hora_ultima_edicao,

            s.qr_code_data,
            s.numero_arco,
            s.solicitante_nome,
            s.gravado_por_nome,
            solicitante.nome as responsavel_solicitacao,
            m.nome_marca,
            mo.nome_modelo,
            c.cod_cor AS nome_cor,       
            sx.nome_sexo,
            s.numeracoes_selecionadas AS codigo_numeracao, -- <<< CORREÇÃO AQUI
            f.nome_fio,
            g.codigo_gaspea,
            cel.nome_celula,
            s.motivo_baixa,
            s.numero_arco,
            cel.nome_celula,
            s.motivo_baixa,
            s.quem_retirou,
            s.celula_destino_nome
        FROM telas_solicitacoes s
        LEFT JOIN user_login solicitante ON s.solicitado_por_id = solicitante.id
        LEFT JOIN telas_gerenciar_marcas m ON s.id_marca = m.id
        LEFT JOIN telas_gerenciar_modelos mo ON s.id_modelo = mo.id
        LEFT JOIN telas_gerenciar_cor c ON s.id_cor = c.id 
        LEFT JOIN telas_gerenciar_sexo sx ON s.id_sexo = sx.id
        -- <<< REMOVIDO: LEFT JOIN telas_gerenciar_numeracao n ON s.id_numeracao = n.id
        LEFT JOIN telas_gerenciar_fios f ON s.id_fio = f.id
        LEFT JOIN telas_gerenciar_gaspea g ON s.id_gaspea = g.id
        LEFT JOIN telas_gerenciar_celula cel ON s.id_celula = cel.id
        WHERE s.status IN ('Solicitada', 'Gravada', 'Exclusão Solicitada', 'Estragada')
        ORDER BY s.status ASC, s.data_solicitacao ASC;
    `;

    db.query(query, (err, results) => {
        if (err) {
            console.error('Erro ao buscar solicitações pendentes/gravadas:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        const finalResults = results.map(row => {
            return {
                ...row,
                nome_cor: row.nome_cor
            };
        });
        res.status(200).json(finalResults);
    });
});

// ROTA PUT: Atualiza uma solicitação (AGORA COM LOG)
// ROTA PUT: Atualizar status e detalhes (Edição / Fast Track)
app.put('/api/telas/solicitacoes/:id/update', authenticateToken, (req, res) => {
    const { id } = req.params;
    const {
        status,
        gravado_por_nome,
        numero_arco,
        motivo_baixa,
        quem_retirou,        // Novo campo vindo do Fast Track
        celula_destino_nome  // Novo campo vindo do Fast Track
    } = req.body;

    let updateFields = [];
    let queryParams = [];

    // --- Lógica de Status e Datas ---
    if (status) {
        updateFields.push('status = ?');
        queryParams.push(status);

        // Se mudou para "Gravada": Registra data de gravação
        if (status === 'Gravada') {
            updateFields.push('data_gravacao = NOW()');
        }

        // Se mudou para "Em Uso" (Fast Track ou Entrega Normal):
        // 1. Registra data de retirada
        // 2. Garante que data_gravacao exista (se pulou direto de "Solicitada", usa o momento atual)
        if (status === 'Em Uso') {
            updateFields.push('data_retirada = NOW()');
            updateFields.push('data_gravacao = COALESCE(data_gravacao, NOW())');
        }
    }

    // --- Campos de Texto ---
    // Verifica se os campos vieram no body para atualizar ou limpar (caso null)
    if (gravado_por_nome !== undefined) {
        updateFields.push('gravado_por_nome = ?');
        queryParams.push(gravado_por_nome);
    }

    if (numero_arco !== undefined) {
        updateFields.push('numero_arco = ?');
        queryParams.push(numero_arco);
    }

    if (motivo_baixa !== undefined) {
        updateFields.push('motivo_baixa = ?');
        queryParams.push(motivo_baixa);
    }

    // --- Novos Campos do Fast Track ---
    if (quem_retirou !== undefined) {
        updateFields.push('quem_retirou = ?');
        queryParams.push(quem_retirou);
    }

    if (celula_destino_nome !== undefined) {
        updateFields.push('celula_destino_nome = ?');
        queryParams.push(celula_destino_nome);
    }

    // Rastreio de última edição
    updateFields.push('data_hora_ultima_edicao = NOW()');

    // Validação básica
    if (updateFields.length === 0) {
        return res.status(400).json({ error: 'Nenhum campo fornecido para atualização.' });
    }

    queryParams.push(id);

    // Execução da Query
    const query = `UPDATE telas_solicitacoes SET ${updateFields.join(', ')} WHERE id = ?`;

    db.query(query, queryParams, (err, result) => {
        if (err) {
            console.error('Erro ao atualizar solicitação (Fast Track):', err);
            return res.status(500).json({ error: 'Erro ao atualizar dados no servidor.' });
        }

        if (result.affectedRows === 0) {
            return res.status(404).json({ error: 'Solicitação não encontrada.' });
        }

        res.json({ message: 'Solicitação atualizada com sucesso!' });

        // Notifica painéis (TV) e outros usuários
        notifyClients();
    });
});

// ROTA PUT: Processar a gravação de uma tela (VERSÃO CORRIGIDA E ROBUSTA)
app.put('/api/telas/solicitacoes/:id/gravar', authenticateToken, (req, res) => {
    const { id } = req.params;
    const { gravado_por_nome } = req.body;
    const responsavel_registro_id = req.user.id;

    if (!gravado_por_nome) {
        return res.status(400).json({ error: 'O nome do responsável pela gravação é obrigatório.' });
    }

    const dataGravacao = new Date();

    // A coluna 'qr_code_data' foi removida da atualização.
    const updateQuery = `
        UPDATE telas_solicitacoes 
        SET 
            status = 'Gravada', 
            responsavel_gravacao_id = ?, 
            gravado_por_nome = ?,
            data_gravacao = ?
        WHERE id = ? AND status = 'Solicitada';
    `;
    const values = [responsavel_registro_id, gravado_por_nome, dataGravacao, id];

    db.query(updateQuery, values, (err, result) => {
        if (err) {
            console.error('Erro ao atualizar status da solicitação:', err);
            return res.status(500).json({ error: 'Erro interno do servidor ao gravar a tela.' });
        }
        if (result.affectedRows === 0) {
            return res.status(404).json({ error: 'Solicitação não encontrada ou já foi gravada por outro usuário.' });
        }

        // A resposta agora é apenas uma mensagem de sucesso, sem dados de QR Code.
        res.status(200).json({ message: 'Tela gravada com sucesso!' });
    });
});

// ROTA GET: Listar TODAS as solicitações (para 'central_telas_page.dart' - Aba Histórico/Todas)
app.get('/api/telas/solicitacoes/all', authenticateToken, (req, res) => {
    const query = `
        SELECT 
            s.id, s.status, 
            DATE_FORMAT(s.data_solicitacao, '%Y-%m-%dT%H:%i:%s') AS data_solicitacao,
            DATE_FORMAT(s.data_gravacao, '%Y-%m-%dT%H:%i:%s') AS data_gravacao,
            DATE_FORMAT(s.data_enderecamento, '%Y-%m-%dT%H:%i:%s') AS data_enderecamento,
            DATE_FORMAT(s.data_retirada, '%Y-%m-%dT%H:%i:%s') AS data_retirada,
            DATE_FORMAT(s.data_baixa, '%Y-%m-%dT%H:%i:%s') AS data_baixa,
            s.local_corredor, s.local_posicao, s.local_nivel, s.local_volume,
            s.solicitante_nome,
            s.quem_retirou, 
            solicitante.nome as responsavel_solicitacao,
            s.gravado_por_nome,
            m.nome_marca, mo.nome_modelo, 
            c.cod_cor AS nome_cor,       
            sx.nome_sexo,
            s.numeracoes_selecionadas AS codigo_numeracao, -- <<< CORREÇÃO AQUI
            f.nome_fio, g.codigo_gaspea,
            cel.nome_celula,
            s.celula_destino_nome,
            s.numero_arco,
            s.motivo_baixa
        FROM telas_solicitacoes s
        LEFT JOIN user_login solicitante ON s.solicitado_por_id = solicitante.id
        LEFT JOIN user_login gravador ON s.responsavel_gravacao_id = gravador.id
        LEFT JOIN telas_gerenciar_marcas m ON s.id_marca = m.id
        LEFT JOIN telas_gerenciar_modelos mo ON s.id_modelo = mo.id
        LEFT JOIN telas_gerenciar_cor c ON s.id_cor = c.id
        LEFT JOIN telas_gerenciar_sexo sx ON s.id_sexo = sx.id
        -- <<< REMOVIDO: LEFT JOIN telas_gerenciar_numeracao n ON s.id_numeracao = n.id
        LEFT JOIN telas_gerenciar_fios f ON s.id_fio = f.id
        LEFT JOIN telas_gerenciar_gaspea g ON s.id_gaspea = g.id
        LEFT JOIN telas_gerenciar_celula cel ON s.id_celula = cel.id
        ORDER BY s.data_solicitacao DESC;
    `;

    db.query(query, (err, results) => {
        if (err) {
            console.error('Erro ao buscar todas as solicitações:', err); // Este foi o erro do seu log
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }

        res.status(200).json(results);
    });
});;

// ROTA GET: (NOVA) Busca solicitações de forma paginada e com filtros
app.get('/api/telas/solicitacoes/paginadas', authenticateToken, async (req, res) => {
    // 1. Extrai os parâmetros de consulta (filtros e paginação)
    const {
        status,
        page = 1,
        limit = 15, // Define um limite padrão de 50 itens por página
        marca,
        modelo,
        gaspea,
        cor,
        numeracao,
        fio,
        sexo
    } = req.query;

    if (!status) {
        return res.status(400).json({ error: 'O parâmetro "status" é obrigatório.' });
    }

    // 2. Constrói a consulta SQL dinamicamente
    const whereClauses = [];
    const params = [];

    // --- Filtro de Status (Obrigatório) ---
    if (status === 'Pendentes') {
        // Usado por central_telas_page (Aba 1) e gravar_tela_page (Aba 1)
        whereClauses.push("s.status IN ('Solicitada', 'Exclusão Solicitada', 'Estragada')");
    } else if (status === 'GravadasEHistorico') {
        // NOVO: Usado por gravar_tela_page (Aba 2)
        whereClauses.push("s.status IN ('Gravada', 'Cancelado')");
    } else {
        // Usado por central_telas_page (Abas 2, 3, 4)
        whereClauses.push("s.status = ?");
        params.push(status);
    }

    // --- Filtros Adicionais (Opcionais) ---
    if (marca) {
        whereClauses.push("m.nome_marca = ?");
        params.push(marca);
    }
    if (modelo) {
        whereClauses.push("mo.nome_modelo = ?");
        params.push(modelo);
    }
    if (gaspea) {
        whereClauses.push("g.codigo_gaspea = ?");
        params.push(gaspea);
    }
    if (cor) {
        whereClauses.push("c.cod_cor = ?");
        params.push(cor);
    }
    if (numeracao) {
        // A coluna 'numeracoes_selecionadas' armazena o texto (ex: "35 / 36")
        whereClauses.push("s.numeracoes_selecionadas = ?");
        params.push(numeracao);
    }
    if (fio) {
        whereClauses.push("f.nome_fio = ?");
        params.push(fio);
    }
    if (sexo) {
        whereClauses.push("sx.nome_sexo = ?");
        params.push(sexo);
    }

    // --- Cálculo de Paginação ---
    const limitNum = parseInt(limit, 10);
    const offset = (parseInt(page, 10) - 1) * limitNum;

    // 3. Monta a string final da consulta
    // Esta parte é idêntica à sua rota /all
    const baseQuery = `
        FROM telas_solicitacoes s
        LEFT JOIN user_login solicitante ON s.solicitado_por_id = solicitante.id
        LEFT JOIN user_login gravador ON s.responsavel_gravacao_id = gravador.id
        LEFT JOIN telas_gerenciar_marcas m ON s.id_marca = m.id
        LEFT JOIN telas_gerenciar_modelos mo ON s.id_modelo = mo.id
        LEFT JOIN telas_gerenciar_cor c ON s.id_cor = c.id
        LEFT JOIN telas_gerenciar_sexo sx ON s.id_sexo = sx.id
        LEFT JOIN telas_gerenciar_fios f ON s.id_fio = f.id
        LEFT JOIN telas_gerenciar_gaspea g ON s.id_gaspea = g.id
        LEFT JOIN telas_gerenciar_celula cel ON s.id_celula = cel.id
    `;

    // Constrói a cláusula WHERE final
    const whereString = `WHERE ${whereClauses.join(' AND ')}`;

    try {
        const connection = await db.promise();

        // 4. Executa a query de CONTAGEM TOTAL (para o frontend saber o total de páginas)
        const countQuery = `SELECT COUNT(s.id) as totalItems ${baseQuery} ${whereString}`;
        const [countResult] = await connection.query(countQuery, params);
        const totalItems = countResult[0].totalItems;

        // 5. Executa a query de DADOS PAGINADOS
        // (Campos selecionados copiados da sua rota /all)
        const dataQuery = `
            SELECT 
                s.id, s.status, 
                DATE_FORMAT(s.data_solicitacao, '%Y-%m-%dT%H:%i:%s') AS data_solicitacao,
                DATE_FORMAT(s.data_gravacao, '%Y-%m-%dT%H:%i:%s') AS data_gravacao,
                DATE_FORMAT(s.data_enderecamento, '%Y-%m-%dT%H:%i:%s') AS data_enderecamento,
                DATE_FORMAT(s.data_retirada, '%Y-%m-%dT%H:%i:%s') AS data_retirada,
                DATE_FORMAT(s.data_baixa, '%Y-%m-%dT%H:%i:%s') AS data_baixa,
                s.local_corredor, s.local_posicao, s.local_nivel, s.local_volume,
                s.solicitante_nome,
                s.quem_retirou, 
                solicitante.nome as responsavel_solicitacao,
                s.gravado_por_nome,
                m.nome_marca, mo.nome_modelo, 
                c.cod_cor AS nome_cor,       
                sx.nome_sexo,
                s.numeracoes_selecionadas AS codigo_numeracao,
                f.nome_fio, g.codigo_gaspea,
                cel.nome_celula,
                s.celula_destino_nome,
                s.numero_arco,
                s.motivo_baixa
            ${baseQuery}
            ${whereString}
            ORDER BY s.data_solicitacao DESC
            LIMIT ? OFFSET ?
        `;

        // Adiciona os parâmetros de paginação
        const [solicitacoes] = await connection.query(dataQuery, [...params, limitNum, offset]);

        // 6. Retorna a resposta completa
        res.status(200).json({
            totalItems: totalItems,
            totalPages: Math.ceil(totalItems / limitNum),
            currentPage: parseInt(page, 10),
            solicitacoes: solicitacoes
        });

    } catch (err) {
        console.error('Erro ao buscar solicitações paginadas:', err);
        res.status(500).json({ error: 'Erro interno do servidor.' });
    }
});

// ROTA PUT: Registrar a retirada de uma tela do estoque (AGORA COM LOG)
app.put('/api/telas/solicitacoes/:id/retirar', authenticateToken, async (req, res) => {
    const { id } = req.params;
    const { quem_retirou, celula_destino_nome } = req.body;
    const alterado_por_id = req.user.id; // Pega o ID do usuário logado

    if (!quem_retirou || !celula_destino_nome) {
        return res.status(400).json({ error: 'Os campos "Quem Retirou" e "Célula de Destino" são obrigatórios.' });
    }

    const dataRetirada = new Date();
    const motivoLog = `Retirada por ${quem_retirou} para Célula ${celula_destino_nome}`;

    let connection;
    try {
        connection = await db.promise().getConnection();
        await connection.beginTransaction();

        // 1. Verificar o status atual
        const [rows] = await connection.query("SELECT status FROM telas_solicitacoes WHERE id = ? AND status = 'Disponível'", [id]);
        if (rows.length === 0) {
            await connection.rollback();
            connection.release();
            return res.status(404).json({ error: 'Tela não encontrada ou não está com status "Disponível".' });
        }
        const statusAnterior = rows[0].status; // 'Disponível'

        // 2. Atualizar a tabela principal
        const updateQuery = `
            UPDATE telas_solicitacoes 
            SET 
                status = 'Em Uso', 
                quem_retirou = ?,
                data_retirada = ?,
                celula_destino_nome = ?,
                local_corredor = NULL,
                local_posicao = NULL,
                local_nivel = NULL,
                local_volume = NULL
            WHERE id = ?;
        `;
        await connection.query(updateQuery, [quem_retirou, dataRetirada, celula_destino_nome, id]);

        // 3. Inserir o registro de log
        const logQuery = `
            INSERT INTO telas_solicitacoes_historico
            (solicitacao_id, status_anterior, status_novo, alterado_por_id, motivo)
            VALUES (?, ?, ?, ?, ?)
        `;
        await connection.query(logQuery, [id, statusAnterior, 'Em Uso', alterado_por_id, motivoLog]);

        // 4. Finalizar
        await connection.commit();
        connection.release();

        broadcast(JSON.stringify({ type: 'TELAS_UPDATE' }));
        res.status(200).json({ message: 'Retirada de tela registrada com sucesso!' });

    } catch (err) {
        if (connection) await connection.rollback();
        if (connection) connection.release();
        console.error('Erro ao registrar retirada da tela:', err);
        return res.status(500).json({ error: 'Erro interno do servidor ao registrar a retirada.' });
    }
});

// ROTA PUT: Dar entrada de uma tela no estoque (entrega) (AGORA COM LOG)
app.put('/api/telas/solicitacoes/:id/entregar', authenticateToken, async (req, res) => {
    const { id } = req.params;
    const { corredor, posicao, nivel, volume } = req.body;
    const alterado_por_id = req.user.id; // Pega o ID do usuário logado

    if (!corredor || !posicao || !nivel || !volume) {
        return res.status(400).json({ error: 'Todos os campos de localização são obrigatórios.' });
    }

    const localizacao = `C${corredor}${posicao}-N${nivel}-V${volume}`;
    const motivoLog = `Endereçado em ${localizacao}`;

    let connection;
    try {
        connection = await db.promise().getConnection();
        await connection.beginTransaction();

        // 1. Verificar o status atual (Pode vir de 'Gravada', 'Em Uso' ou 'Disponível')
        const [rows] = await connection.query("SELECT status FROM telas_solicitacoes WHERE id = ? AND (status = 'Gravada' OR status = 'Em Uso' OR status = 'Disponível')", [id]);
        if (rows.length === 0) {
            await connection.rollback();
            connection.release();
            return res.status(404).json({ error: 'Solicitação não encontrada ou status inválido para esta ação.' });
        }
        const statusAnterior = rows[0].status;

        // 2. Verificar se a localização já está ocupada por OUTRA tela
        const [existing] = await connection.query(
            "SELECT id FROM telas_solicitacoes WHERE local_corredor = ? AND local_posicao = ? AND local_nivel = ? AND local_volume = ? AND status = 'Disponível' AND id != ?",
            [corredor, posicao, nivel, volume, id]
        );
        if (existing.length > 0) {
            await connection.rollback();
            connection.release();
            return res.status(409).json({ error: `Localização já ocupada pela Tela #${existing[0].id}.` });
        }

        // 3. Atualizar a tabela principal
        const dataEnderecamento = new Date();
        const updateQuery = `
            UPDATE telas_solicitacoes 
            SET 
                status = 'Disponível', 
                data_enderecamento = ?,
                local_corredor = ?,
                local_posicao = ?,
                local_nivel = ?,
                local_volume = ?
            WHERE id = ?;
        `;
        await connection.query(updateQuery, [dataEnderecamento, corredor, posicao, nivel, volume, id]);

        // 4. Inserir o registro de log (APENAS se o status mudou)
        if (statusAnterior !== 'Disponível') {
            const logQuery = `
                INSERT INTO telas_solicitacoes_historico
                (solicitacao_id, status_anterior, status_novo, alterado_por_id, motivo)
                VALUES (?, ?, ?, ?, ?)
            `;
            await connection.query(logQuery, [id, statusAnterior, 'Disponível', alterado_por_id, motivoLog]);
        }

        // 5. Finalizar
        await connection.commit();
        connection.release();

        broadcast(JSON.stringify({ type: 'TELAS_UPDATE' }));
        res.status(200).json({ message: 'Tela registrada no estoque com sucesso!' });

    } catch (err) {
        if (connection) await connection.rollback();
        if (connection) connection.release();
        console.error('Erro ao dar entrada da tela no estoque:', err);
        return res.status(500).json({ error: 'Erro interno do servidor ao registrar a entrega.' });
    }
});

// ROTA GET: Busca apenas as solicitações feitas pelo usuário logado (VERSÃO CORRIGIDA)
app.get('/api/telas/solicitacoes/minhas', authenticateToken, (req, res) => {
    const solicitado_por_id = req.user.id;

    const query = `
        SELECT 
            s.id, s.status, 
            DATE_FORMAT(s.data_solicitacao, '%Y-%m-%dT%H:%i:%s') AS data_solicitacao,
            m.nome_marca, mo.nome_modelo, 
            c.cod_cor AS nome_cor,
            sx.nome_sexo,
            s.numeracoes_selecionadas AS codigo_numeracao, -- <<< CORREÇÃO AQUI
            f.nome_fio, g.codigo_gaspea, cel.nome_celula,
            s.solicitante_nome,
            ul.nome AS responsavel_solicitacao,
            s.id_marca, s.id_modelo, s.id_cor, s.id_sexo,
            s.id_fio, s.id_gaspea, s.id_celula
            -- s.id_numeracao FOI REMOVIDO DO SELECT
        FROM telas_solicitacoes s
        LEFT JOIN user_login ul ON s.solicitado_por_id = ul.id
        LEFT JOIN telas_gerenciar_marcas m ON s.id_marca = m.id
        LEFT JOIN telas_gerenciar_modelos mo ON s.id_modelo = mo.id
        LEFT JOIN telas_gerenciar_cor c ON s.id_cor = c.id
        LEFT JOIN telas_gerenciar_sexo sx ON s.id_sexo = sx.id
        -- <<< REMOVIDO: LEFT JOIN telas_gerenciar_numeracao n ON s.id_numeracao = n.id
        LEFT JOIN telas_gerenciar_fios f ON s.id_fio = f.id
        LEFT JOIN telas_gerenciar_gaspea g ON s.id_gaspea = g.id
        LEFT JOIN telas_gerenciar_celula cel ON s.id_celula = cel.id
        WHERE s.solicitado_por_id = ?
        ORDER BY s.data_solicitacao DESC;
    `;

    db.query(query, [solicitado_por_id], (err, results) => {
        if (err) {
            console.error('Erro ao buscar minhas solicitações:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        res.status(200).json(results);
    });
});

// O método continua DELETE para não quebrar o frontend, mas a ação interna mudou.
app.delete('/api/telas/solicitacoes/:id', authenticateToken, async (req, res) => {
    const { id } = req.params;
    // A pessoa que deleta é o admin/operador (de gravar_tela_page), não o solicitante
    const alterado_por_id = req.user.id;

    let connection;
    try {
        connection = await db.promise().getConnection();
        await connection.beginTransaction();

        // 1. Verificar o status atual
        // Permite cancelar nos status 'Solicitada' ou 'Exclusão Solicitada'
        const [rows] = await connection.query("SELECT status FROM telas_solicitacoes WHERE id = ? AND status IN ('Solicitada', 'Exclusão Solicitada')", [id]);
        if (rows.length === 0) {
            await connection.rollback();
            connection.release();
            // Verifica se o usuário que está tentando deletar é o dono
            const [owner] = await connection.query("SELECT solicitado_por_id, status FROM telas_solicitacoes WHERE id = ?", [id]);
            if (owner.length > 0 && owner[0].solicitado_por_id == alterado_por_id && owner[0].status == 'Solicitada') {
                // Se o próprio usuário está tentando deletar uma solicitação 'Solicitada'
                // (Isso vem da 'solicitar_tela_page' que foi removida, mas vamos manter a lógica)
            } else {
                return res.status(404).json({ error: 'Solicitação não encontrada ou não pode ser cancelada neste status.' });
            }
        }

        const statusAnterior = rows.length > 0 ? rows[0].status : 'Solicitada'; // Fallback para a lógica antiga

        // 2. Atualizar a tabela principal para 'Cancelado' (em vez de DELETE)
        const updateQuery = `
            UPDATE telas_solicitacoes 
            SET status = 'Cancelado', data_hora_ultima_edicao = NOW() 
            WHERE id = ?
        `;
        await connection.query(updateQuery, [id]);

        // 3. Inserir o registro de log
        const logQuery = `
            INSERT INTO telas_solicitacoes_historico
            (solicitacao_id, status_anterior, status_novo, alterado_por_id, motivo)
            VALUES (?, ?, ?, ?, ?)
        `;
        await connection.query(logQuery, [id, statusAnterior, 'Cancelado', alterado_por_id, 'Exclusão/Cancelamento confirmado por operador']);

        // 4. Finalizar
        await connection.commit();
        connection.release();

        broadcast(JSON.stringify({ type: 'TELAS_UPDATE' }));
        res.status(200).json({ message: 'Solicitação cancelada com sucesso!' }); // Mensagem mudou de 'excluída' para 'cancelada'

    } catch (err) {
        if (connection) await connection.rollback();
        if (connection) connection.release();
        console.error('Erro ao cancelar (delete) solicitação:', err);
        return res.status(500).json({ error: 'Erro interno do servidor.' });
    }
});

// ROTA PUT: Solicitar exclusão (AGORA COM LOG)
app.put('/api/telas/solicitacoes/:id/solicitar-exclusao', authenticateToken, async (req, res) => {
    const { id } = req.params;
    const solicitante_id = req.user.id;

    let connection;
    try {
        connection = await db.promise().getConnection();
        await connection.beginTransaction();

        // 1. Verificar o status
        const [rows] = await connection.query("SELECT status FROM telas_solicitacoes WHERE id = ? AND solicitado_por_id = ? AND status = 'Solicitada'", [id, solicitante_id]);
        if (rows.length === 0) {
            await connection.rollback();
            connection.release();
            return res.status(404).json({ error: 'Solicitação não encontrada, já pode ter sido processada ou você não tem permissão para esta ação.' });
        }
        const statusAnterior = rows[0].status; // 'Solicitada'

        // 2. Atualizar a tabela principal
        const updateQuery = `
            UPDATE telas_solicitacoes 
            SET status = 'Exclusão Solicitada' 
            WHERE id = ?
        `;
        await connection.query(updateQuery, [id]);

        // 3. Inserir o registro de log
        const logQuery = `
            INSERT INTO telas_solicitacoes_historico
            (solicitacao_id, status_anterior, status_novo, alterado_por_id, motivo)
            VALUES (?, ?, ?, ?, ?)
        `;
        await connection.query(logQuery, [id, statusAnterior, 'Exclusão Solicitada', solicitante_id, 'Solicitação de exclusão pelo usuário']);

        // 4. Finalizar
        await connection.commit();
        connection.release();

        broadcast(JSON.stringify({ type: 'TELAS_UPDATE' }));
        res.status(200).json({ message: 'Solicitação de exclusão enviada para análise.' });

    } catch (err) {
        if (connection) await connection.rollback();
        if (connection) connection.release();
        console.error('Erro ao solicitar exclusão:', err);
        return res.status(500).json({ error: 'Erro interno do servidor.' });
    }
});

// <<< ROTA NOVA PARA A LISTA DETALHADA DO DASHTV >>>
// ROTA GET: Lista detalhada para o Dashboard TV (COM DATA DE GRAVAÇÃO)
app.get('/api/telas/dashboard/detailed-list', authenticateToken, (req, res) => {
    const query = `
        SELECT 
            s.id, 
            s.status, 
            s.local_corredor, 
            s.local_posicao, 
            s.local_nivel, 
            s.local_volume, 
            s.solicitante_nome, 
            s.quem_retirou, 
            s.gravado_por_nome,
            s.celula_destino_nome, 
            s.numero_arco,
            -- DATAS IMPORTANTES
            DATE_FORMAT(s.data_solicitacao, '%Y-%m-%dT%H:%i:%s') AS data_solicitacao,
            DATE_FORMAT(s.data_gravacao, '%Y-%m-%dT%H:%i:%s') AS data_gravacao, -- <<< ADICIONADO AQUI
            
            -- JOINS PARA NOMES LEGÍVEIS
            m.nome_marca, 
            mo.nome_modelo, 
            c.cod_cor, 
            sx.nome_sexo, 
            f.nome_fio, 
            g.codigo_gaspea, 
            cel.nome_celula
            
        FROM telas_solicitacoes s
        LEFT JOIN telas_gerenciar_marcas m ON s.id_marca = m.id
        LEFT JOIN telas_gerenciar_modelos mo ON s.id_modelo = mo.id
        LEFT JOIN telas_gerenciar_cor c ON s.id_cor = c.id
        LEFT JOIN telas_gerenciar_sexo sx ON s.id_sexo = sx.id
        LEFT JOIN telas_gerenciar_fios f ON s.id_fio = f.id
        LEFT JOIN telas_gerenciar_gaspea g ON s.id_gaspea = g.id
        LEFT JOIN telas_gerenciar_celula cel ON s.id_celula = cel.id
        
        -- Filtra apenas os status relevantes para o Dashboard se necessário
        WHERE s.status IN ('Solicitada', 'Gravada', 'Disponível', 'Em Uso')
        
        ORDER BY 
            CASE s.status
                WHEN 'Solicitada' THEN 1
                WHEN 'Gravada' THEN 2
                WHEN 'Disponível' THEN 3
                WHEN 'Em Uso' THEN 4
                ELSE 5
            END,
            s.data_solicitacao DESC;
    `;

    db.query(query, (err, results) => {
        if (err) {
            console.error('Erro ao buscar lista detalhada do dashboard:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        res.status(200).json(results);
    });
});

// ROTA POST: Criar uma nova solicitação de tela
// (Esta rota recebe o array de numerações e a quantidade e cria os registros)
app.post('/api/telas/solicitacoes', authenticateToken, async (req, res) => {
    const solicitado_por_id = req.user.id;
    const {
        id_marca, id_modelo,
        ids_numeracao, // Recebe o array 'ids_numeracao'
        id_fio, id_gaspea, id_sexo, id_cor,
        solicitante_nome,
        id_celula
    } = req.body;

    if (!id_marca || !id_modelo || !Array.isArray(ids_numeracao) || ids_numeracao.length === 0 ||
        !id_fio || !id_gaspea || !id_sexo || !id_cor || !id_celula) {
        return res.status(400).json({ error: 'Todos os campos do formulário, incluindo pelo menos uma numeração, são obrigatórios.' });
    }

    let connection;
    try {
        connection = await db.promise().getConnection();
        await connection.beginTransaction();

        // Passo 1: Buscar os nomes das numerações baseado nos IDs recebidos
        const [numeracaoRows] = await connection.query(
            'SELECT codigo_numeracao FROM telas_gerenciar_numeracao WHERE id IN (?)',
            [ids_numeracao]
        );

        if (numeracaoRows.length !== ids_numeracao.length) {
            throw new Error('Uma ou mais numerações selecionadas não foram encontradas.');
        }

        const numeracoesString = numeracaoRows.map(row => row.codigo_numeracao).join(' / ');

        // Passo 2: Inserir o registro principal
        const insertSolicitacaoQuery = `
            INSERT INTO telas_solicitacoes 
            (id_marca, id_modelo, numeracoes_selecionadas, id_fio, id_gaspea, id_sexo, id_cor, solicitado_por_id, solicitante_nome, id_celula, status) 
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'Solicitada')
        `;
        const [result] = await connection.query(insertSolicitacaoQuery, [
            id_marca, id_modelo, numeracoesString, id_fio, id_gaspea,
            id_sexo, id_cor, solicitado_por_id,
            solicitante_nome || null, id_celula
        ]);

        const novaSolicitacaoId = result.insertId;

        // Passo 3: Inserir o primeiro registro de log
        const logQuery = `
            INSERT INTO telas_solicitacoes_historico
            (solicitacao_id, status_anterior, status_novo, alterado_por_id, motivo)
            VALUES (?, NULL, ?, ?, ?)
        `;
        await connection.query(logQuery, [novaSolicitacaoId, 'Solicitada', solicitado_por_id, 'Criação do registro']);

        // Passo 4: Finalizar
        await connection.commit();
        connection.release();

        broadcast(JSON.stringify({ type: 'TELAS_UPDATE' }));

        res.status(201).json({
            message: `Solicitação #${novaSolicitacaoId} (com ${numeracaoRows.length} numerações) criada com sucesso!`
        });

    } catch (err) {
        if (connection) await connection.rollback();
        if (connection) connection.release();
        console.error('Erro ao criar solicitação de tela (única):', err);
        return res.status(500).json({ error: 'Erro interno do servidor ao criar solicitação.', details: err.message });
    }
});

// ROTA GET (NOVA): Buscar o histórico de uma solicitação específica
app.get('/api/telas/solicitacoes/:id/historico', authenticateToken, (req, res) => {
    const { id } = req.params;

    const query = `
        SELECT 
            h.id,
            h.solicitacao_id,
            h.status_anterior,
            h.status_novo,
            h.data_mudanca,
            h.motivo,
            u.nome as alterado_por_nome
        FROM telas_solicitacoes_historico h
        LEFT JOIN user_login u ON h.alterado_por_id = u.id
        WHERE h.solicitacao_id = ?
        ORDER BY h.data_mudanca ASC
    `;

    db.query(query, [id], (err, results) => {
        if (err) {
            console.error('Erro ao buscar histórico da solicitação:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        if (results.length === 0) {
            return res.status(404).json({ error: 'Nenhum histórico encontrado para esta solicitação.' });
        }
        res.status(200).json(results);
    });
});

// --- ROTAS DE GERENCIAMENTO DE GRUPOS E MEMBROS (CORRIGIDAS) ---

// 1. Listar membros de um grupo específico
// CORREÇÃO: Tabela ajustada para 'user_login' com base no seu schema
app.get('/api/chat/groups/:groupId/members', authenticateToken, (req, res) => {
    const groupId = req.params.groupId;

    const sql = `
        SELECT u.id, u.nome, u.cracha
        FROM user_login u
        JOIN chat_group_members gm ON u.id = gm.user_id
        WHERE gm.group_id = ?
    `;

    db.query(sql, [groupId], (err, results) => {
        if (err) {
            console.error('[ERRO DB] Listar membros:', err);
            return res.status(500).json({ error: 'Erro ao buscar membros.' });
        }
        res.status(200).json(results);
    });
});

// 2. Adicionar membro ao grupo
app.post('/api/chat/groups/add-member', authenticateToken, (req, res) => {
    const { groupId, userId } = req.body;

    if (!groupId || !userId) {
        return res.status(400).json({ error: 'Dados incompletos.' });
    }

    // Verifica se já é membro para evitar duplicidade
    const checkSql = 'SELECT * FROM chat_group_members WHERE group_id = ? AND user_id = ?';
    db.query(checkSql, [groupId, userId], (err, results) => {
        if (err) return res.status(500).json({ error: 'Erro de verificação.' });
        
        if (results.length > 0) {
            return res.status(400).json({ error: 'Usuário já está no grupo.' });
        }

        // Insere o membro
        const sql = 'INSERT INTO chat_group_members (group_id, user_id, joined_at) VALUES (?, ?, NOW())';
        db.query(sql, [groupId, userId], (err, result) => {
            if (err) {
                console.error('[ERRO DB] Adicionar membro:', err);
                return res.status(500).json({ error: 'Erro ao adicionar membro.' });
            }
            res.status(201).json({ message: 'Membro adicionado com sucesso.' });
        });
    });
});

// 3. Remover membro do grupo
app.post('/api/chat/groups/remove-member', authenticateToken, (req, res) => {
    const { groupId, userId } = req.body;

    const sql = 'DELETE FROM chat_group_members WHERE group_id = ? AND user_id = ?';
    db.query(sql, [groupId, userId], (err, result) => {
        if (err) {
            console.error('[ERRO DB] Remover membro:', err);
            return res.status(500).json({ error: 'Erro ao remover membro.' });
        }
        res.status(200).json({ message: 'Membro removido com sucesso.' });
    });
});

// 4. Excluir grupo
app.delete('/api/chat/groups/:groupId', authenticateToken, (req, res) => {
    const groupId = req.params.groupId;

    // A exclusão depende do ON DELETE CASCADE configurado no banco MySQL
    // Se não estiver configurado, execute DELETE FROM chat_messages... e chat_group_members... antes.
    const sql = 'DELETE FROM chat_groups WHERE id = ?';
    
    db.query(sql, [groupId], (err, result) => {
        if (err) {
            console.error('[ERRO DB] Deletar grupo:', err);
            return res.status(500).json({ error: 'Erro ao deletar grupo.' });
        }
        if (result.affectedRows === 0) {
            return res.status(404).json({ error: 'Grupo não encontrado.' });
        }
        res.status(200).json({ message: 'Grupo excluído com sucesso.' });
    });
});



// ROTA GET (NOVA): Retorna um mapa de todas as posições de estoque OCUPADAS
app.get('/api/telas/estoque/mapa-visual', authenticateToken, async (req, res) => {
    try {
        // Seleciona apenas as telas que estão fisicamente no estoque
        // e inclui os detalhes necessários para o popup de informações.
        const query = `
            SELECT 
                s.id as solicitacao_id,
                s.local_corredor, 
                s.local_posicao, 
                s.local_nivel, 
                s.local_volume,
                m.nome_marca,
                mo.nome_modelo,
                s.numeracoes_selecionadas,
                c.cod_cor
            FROM telas_solicitacoes s
            LEFT JOIN telas_gerenciar_marcas m ON s.id_marca = m.id
            LEFT JOIN telas_gerenciar_modelos mo ON s.id_modelo = mo.id
            LEFT JOIN telas_gerenciar_cor c ON s.id_cor = c.id
            WHERE 
                s.status = 'Disponível' 
                AND s.local_corredor IS NOT NULL
                AND s.local_posicao IS NOT NULL
                AND s.local_nivel IS NOT NULL
                AND s.local_volume IS NOT NULL;
        `;

        db.query(query, (err, results) => {
            if (err) {
                console.error('Erro ao buscar mapa de estoque:', err);
                return res.status(500).json({ error: 'Erro interno do servidor.' });
            }
            res.status(200).json(results);
        });

    } catch (e) {
        console.error('Erro ao processar mapa de estoque:', e);
        res.status(500).json({ error: 'Erro interno.' });
    }
});

// ROTA GET (NOVA): Buscar o log de histórico de status específicos
app.get('/api/telas/solicitacoes/log-status', authenticateToken, (req, res) => {
    // Busca logs onde o status NOVO foi 'Solicitada' ou 'Estragada'
    const query = `
        SELECT 
            h.id as log_id,
            h.solicitacao_id,
            h.status_anterior,
            h.status_novo,
            h.data_mudanca,
            h.motivo,
            u.nome as alterado_por_nome,
            s.id as solicitacao_id_ref,
            m.nome_marca,
            mo.nome_modelo,
            s.numeracoes_selecionadas,
            c.cod_cor
        FROM telas_solicitacoes_historico h
        LEFT JOIN user_login u ON h.alterado_por_id = u.id
        LEFT JOIN telas_solicitacoes s ON h.solicitacao_id = s.id
        LEFT JOIN telas_gerenciar_marcas m ON s.id_marca = m.id
        LEFT JOIN telas_gerenciar_modelos mo ON s.id_modelo = mo.id
        LEFT JOIN telas_gerenciar_cor c ON s.id_cor = c.id
        WHERE 
            h.status_novo IN ('Solicitada', 'Estragada')
        ORDER BY 
            h.data_mudanca DESC;
    `;

    db.query(query, (err, results) => {
        if (err) {
            console.error('Erro ao buscar log de status:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        res.status(200).json(results);
    });
});

// Rota para buscar histórico P2P (Um para Um)
app.get('/api/chat/messages/:senderId/:recipientId', authenticateToken, (req, res) => {
    const { senderId, recipientId } = req.params;

    const query = `
        SELECT * FROM chat_messages 
        WHERE (sender_id = ? AND recipient_id = ? AND is_group = 0)
           OR (sender_id = ? AND recipient_id = ? AND is_group = 0)
        ORDER BY created_at ASC
    `;

    db.query(query, [senderId, recipientId, recipientId, senderId], (err, results) => {
        if (err) {
            console.error('[DATABASE ERROR]:', err);
            return res.status(500).json({ error: 'Erro ao buscar mensagens.' });
        }
        res.status(200).json(results);
    });
});
// Dentro da sua rota POST de mensagens
// Rota para salvar mensagens (HTTP POST) e disparar notificação real-time (WebSocket)
app.post('/api/chat/messages', authenticateToken, (req, res) => {
    const { senderId, senderName, recipientId, groupId, text, isGroup } = req.body;

    if (!text || !senderId) {
        return res.status(400).json({ error: 'Dados da mensagem incompletos.' });
    }

    const query = `
        INSERT INTO chat_messages (sender_id, sender_name, recipient_id, group_id, message_text, is_group) 
        VALUES (?, ?, ?, ?, ?, ?)
    `;

    db.query(query, [senderId, senderName, recipientId, groupId, text, isGroup], (err, result) => {
        if (err) {
            console.error('[ERRO CHAT]:', err.message);
            return res.status(500).json({ error: err.message });
        }

        // ✅ O SEGREDO: Criar o pacote de dados para o WebSocket
        const chatPayload = JSON.stringify({
            type: 'CHAT_MESSAGE',
            payload: {
                userId: senderId,
                userName: senderName,
                text: text,
                isGroup: isGroup,
                groupId: groupId,
                recipientId: recipientId,
                createdAt: new Date()
            }
        });

        // ✅ NOTIFICAR TODOS OS CONECTADOS EM TEMPO REAL
        // O Flutter (DashChatPage) vai capturar isso pelo listener do RealtimeService
        wss.clients.forEach((client) => {
            if (client.readyState === WebSocket.OPEN) {
                client.send(chatPayload);
            }
        });

        res.status(201).json({ id: result.insertId, message: 'Enviada com sucesso.' });
    });
});
// Rota para buscar a lista de todos os usuários ativos para o chat
app.get('/api/chat/users', authenticateToken, (req, res) => {
    const currentUserId = req.user.id;
    const query = `
        SELECT id, nome, email, cracha
        FROM user_login 
        WHERE is_blocked = 0 AND id != ? 
        ORDER BY nome ASC
    `;

    db.query(query, [currentUserId], (err, results) => {
        if (err) return res.status(500).json({ error: 'Erro ao buscar usuários.' });
        const users = results.map(user => ({
            id: user.id.toString(),
            nome: user.nome,
            email: user.email,
            cracha: user.cracha,
        }));
        res.status(200).json(users);
    });
});

// Rota para criar um novo grupo (requer nome e lista de user_ids dos membros)
app.post('/api/chat/groups/create', authenticateToken, (req, res) => {
    const { group_name, member_ids } = req.body;
    const created_by_id = req.user.id;

    if (!group_name || !Array.isArray(member_ids) || member_ids.length < 1) {
        return res.status(400).json({ error: 'Dados insuficientes.' });
    }

    db.getConnection((err, connection) => {
        if (err) return res.status(500).json({ error: 'Erro de conexão.' });

        connection.beginTransaction(async (err) => {
            if (err) { connection.release(); return res.status(500).json({ error: 'Erro de transação.' }); }

            try {
                // 1. Criar o Grupo
                const [groupResult] = await connection.promise().query(
                    'INSERT INTO chat_groups (group_name, created_by_id) VALUES (?, ?)',
                    [group_name, created_by_id]
                );
                const groupId = groupResult.insertId;

                // 2. Adicionar Membros
                const allMembers = Array.from(new Set([...member_ids, created_by_id]));
                const memberValues = allMembers.map(userId => [groupId, userId]);

                await connection.promise().query(
                    'INSERT INTO chat_group_members (group_id, user_id) VALUES ?',
                    [memberValues]
                );

                await connection.commit();
                connection.release();

                // ✅ BROADCAST: Notifica membros sobre o novo grupo
                const broadcastPayload = JSON.stringify({
                    type: 'GROUP_CREATED',
                    payload: { groupId, group_name, members: allMembers }
                });
                
                wss.clients.forEach(client => {
                    if (client.readyState === WebSocket.OPEN && allMembers.includes(client.userId)) {
                        client.send(broadcastPayload);
                    }
                });

                res.status(201).json({ message: 'Grupo criado!', group_id: groupId });
            } catch (dbError) {
                connection.rollback(() => { connection.release(); res.status(500).json({ error: dbError.message }); });
            }
        });
    });
});

// Rota para listar os grupos dos quais o usuário logado é membro
app.get('/api/chat/groups', authenticateToken, (req, res) => {
    const currentUserId = req.user.id;

    const query = `
        SELECT 
            g.id AS group_id, 
            g.group_name,
            g.created_at,
            ul.nome AS created_by_name
        FROM chat_groups g
        JOIN chat_group_members cgm ON g.id = cgm.group_id
        JOIN user_login ul ON g.created_by_id = ul.id
        WHERE cgm.user_id = ? AND g.is_active = TRUE
        ORDER BY g.group_name ASC
    `;

    db.query(query, [currentUserId], (err, results) => {
        if (err) {
            console.error('Erro ao listar grupos:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        res.status(200).json(results);
    });
});


// NOVO: Rota para fazer upload ou atualizar a foto do grupo
app.put('/api/chat/groups/:groupId/photo', authenticateToken, uploadGroups.single('photo'), (req, res) => {
    const { groupId } = req.params;
    if (!req.file) return res.status(400).json({ error: 'Arquivo ausente.' });

    const newPath = path.join('uploads', 'group_fotos', req.file.filename).replace(/\\/g, "/");

    db.query('UPDATE chat_groups SET photo_url = ? WHERE id = ?', [newPath, groupId], (err) => {
        if (err) { fs.unlinkSync(req.file.path); return res.status(500).json({ error: 'Erro no banco.' }); }

        // ✅ BROADCAST: Atualiza a foto para todos
        const payload = JSON.stringify({ type: 'GROUP_PHOTO_UPDATED', payload: { groupId, photo_url: newPath } });
        wss.clients.forEach(c => { if (c.readyState === WebSocket.OPEN) c.send(payload); });

        res.status(200).json({ photo_url: newPath });
    });
});

app.post('/api/chat/upload', authenticateToken, uploadChat.single('file'), (req, res) => {
    if (!req.file) return res.status(400).json({ error: 'Erro no upload.' });

    const mediaUrl = path.join('uploads', 'chat_files', req.file.filename).replace(/\\/g, "/");
    
    res.status(200).json({
        mediaUrl: mediaUrl,
        fileType: req.file.mimetype.startsWith('image/') ? 'image' : 'file',
        fileName: req.file.originalname
    });
});

app.get('/api/chat/messages/group/:groupId', authenticateToken, (req, res) => {
    const { groupId } = req.params;

    const query = `
        SELECT * FROM chat_messages 
        WHERE group_id = ? AND is_group = 1
        ORDER BY created_at ASC
    `;

    db.query(query, [groupId], (err, results) => {
        if (err) return res.status(500).json({ error: 'Erro ao buscar mensagens do grupo.' });
        res.status(200).json(results);
    });
});
/* ---------------------------------------------------------- Rotas TI - Checklist Dinâmico */

// --- NÍVEL 1: TIPOS (BOTÕES/CATEGORIAS) ---
// 1. Criar um novo TIPO (Com lista de Responsáveis)
app.post('/api/ti/tipos', authenticateToken, uploadTiTipos.single('foto'), async (req, res) => {
    const { nome_tipo, criado_por, frequencia_dias, data_inicio } = req.body; // <--- Recebe data_inicio
    let responsaveis_ids = [];
    try { responsaveis_ids = JSON.parse(req.body.responsaveis_ids || '[]'); } catch (e) { }

    const foto_url = req.file ? path.join('uploads', 'ti_checklist_tipos_fotos', req.file.filename).replace(/\\/g, "/") : null;
    const freq = frequencia_dias ? parseInt(frequencia_dias) : 1;
    const dataInicioVal = data_inicio ? data_inicio : new Date(); // <--- Trata data

    const connection = await db.promise().getConnection();
    try {
        await connection.beginTransaction();
        const [result] = await connection.query(
            'INSERT INTO ti_checklist_tipos (nome_tipo, criado_por, frequencia_dias, foto_url, data_inicio) VALUES (?, ?, ?, ?, ?)',
            [nome_tipo, criado_por, freq, foto_url, dataInicioVal]
        );

        const tipoId = result.insertId;
        if (responsaveis_ids.length > 0) {
            const values = responsaveis_ids.map((respId, idx) => [tipoId, respId, idx]);
            await connection.query('INSERT INTO ti_checklist_tipo_responsaveis (tipo_id, responsavel_id, ordem) VALUES ?', [values]);
        }
        await connection.commit();
        res.status(201).json({ message: 'Criado com sucesso!', id: tipoId });
    } catch (err) {
        await connection.rollback();
        res.status(500).json({ error: 'Erro ao criar.' });
    } finally {
        connection.release();
    }
});

// 2. Listar TIPOS (Trazendo a lista de responsáveis formatada)
app.get('/api/ti/tipos', authenticateToken, (req, res) => {
    const query = `
        SELECT 
            t.id, 
            t.nome_tipo, 
            t.frequencia_dias,
            t.foto_url,
            t.tipo_checklist,
            t.data_inicio,  -- << ADICIONADO AQUI
            
            -- Mantido lógica anterior de registros
            MAX(r.data_inicio) as ultima_execucao,
            DATEDIFF(NOW(), MAX(r.data_inicio)) as dias_desde_ultimo,
            
            (
                SELECT JSON_ARRAYAGG(
                    JSON_OBJECT('id', tr.responsavel_id, 'nome', resp.nome_responsavel)
                )
                FROM ti_checklist_tipo_responsaveis tr
                JOIN ti_checklist_resp_tecnico_tp resp ON tr.responsavel_id = resp.id
                WHERE tr.tipo_id = t.id
                ORDER BY tr.ordem ASC
            ) as responsaveis_sequencia

        FROM ti_checklist_tipos t
        LEFT JOIN ti_checklist_registros r ON t.id = r.tipo_id
        WHERE t.ativo = 1
        GROUP BY t.id
        ORDER BY t.nome_tipo ASC
    `;

    db.query(query, (err, results) => {
        if (err) {
            console.error('Erro ao buscar tipos:', err);
            return res.status(500).json({ error: 'Erro ao buscar tipos.' });
        }

        const formatado = results.map(row => ({
            ...row,
            responsaveis_sequencia: row.responsaveis_sequencia ? JSON.parse(JSON.stringify(row.responsaveis_sequencia)) : []
        }));

        res.json(formatado);
    });
});

// 3. Atualizar Tipo (Atualiza a lista de responsáveis)
app.put('/api/ti/tipos/:id', authenticateToken, uploadTiTipos.single('foto'), async (req, res) => {
    const tipoId = req.params.id;
    const { nome_tipo, frequencia_dias, responsaveis_ids, remover_foto, tipo_checklist, data_inicio } = req.body;

    let connection = await db.promise().getConnection();
    try {
        let updateFields = {
            nome_tipo,
            frequencia_dias: parseInt(frequencia_dias),
            tipo_checklist,
            data_inicio // <--- Atualiza data_inicio
        };

        if (remover_foto === 'true') updateFields.foto_url = null;
        else if (req.file) updateFields.foto_url = path.join('uploads', 'ti_checklist_tipos_fotos', req.file.filename).replace(/\\/g, "/");

        await connection.query('UPDATE ti_checklist_tipos SET ? WHERE id = ?', [updateFields, tipoId]);

        if (responsaveis_ids) {
            const ids = JSON.parse(responsaveis_ids);
            await connection.query('DELETE FROM ti_checklist_tipo_responsaveis WHERE tipo_id = ?', [tipoId]);
            if (ids.length > 0) {
                const values = ids.map((respId, idx) => [tipoId, respId, idx]); // Removemos o +1 do index para começar do 0 se preferir, ou manter ordem
                await connection.query('INSERT INTO ti_checklist_tipo_responsaveis (tipo_id, responsavel_id, ordem) VALUES ?', [values]);
            }
        }
        res.json({ message: 'Atualizado com sucesso.' });
    } catch (err) {
        res.status(500).json({ error: 'Erro ao atualizar.' });
    } finally {
        connection.release();
    }
});

// Excluir Tipo (Mantém igual)
app.delete('/api/ti/tipos/:id', authenticateToken, (req, res) => {
    const { id } = req.params;
    const query = 'UPDATE ti_checklist_tipos SET ativo = 0 WHERE id = ?';
    db.query(query, [id], (err, result) => {
        if (err) { console.error('Erro ao excluir tipo:', err); return res.status(500).json({ error: 'Erro ao excluir.' }); }
        res.json({ message: 'Categoria removida com sucesso!' });
    });
});

// --- NÍVEL 2: ITENS (LISTAS DENTRO DA CATEGORIA) ---

// Criar Item
app.post('/api/ti/itens', authenticateToken, uploadTiChecklist.single('foto'), (req, res) => {
    const { tipo_id, nome_item, patrimonio, descricao } = req.body;
    const foto_url = req.file ? path.join('uploads', 'ti_checklist_fotos', req.file.filename).replace(/\\/g, "/") : null;

    if (!tipo_id || !nome_item) {
        if (req.file) fs.unlinkSync(req.file.path);
        return res.status(400).json({ error: 'Tipo ID e Nome do Item são obrigatórios.' });
    }

    const query = 'INSERT INTO ti_checklist_itens (tipo_id, nome_item, patrimonio, descricao, foto_url) VALUES (?, ?, ?, ?, ?)';

    // Adicionado 'descricao || null' nos parâmetros
    db.query(query, [tipo_id, nome_item, patrimonio || null, descricao || null, foto_url], (err, result) => {
        if (err) {
            console.error("Erro ao criar item:", err);
            if (req.file) fs.unlinkSync(req.file.path);
            return res.status(500).json({ error: 'Erro ao criar item.' });
        }
        res.status(201).json({ message: 'Item criado!', id: result.insertId, foto_url: foto_url });
    });
});
// Listar Itens (TRAZENDO PATRIMONIO E FOTO)
app.get('/api/ti/itens/:tipoId', authenticateToken, (req, res) => {
    const { tipoId } = req.params;

    // CORREÇÃO: Nome da tabela alterado para 'ti_checklist_itens'
    const query = `
        SELECT * FROM ti_checklist_itens 
        WHERE tipo_id = ? 
        ORDER BY nome_item ASC
    `;

    db.query(query, [tipoId], (err, results) => {
        if (err) {
            console.error('Erro ao buscar itens:', err);
            return res.status(500).json({ error: 'Erro ao buscar itens.' });
        }
        res.json(results);
    });
});
// Excluir Item (Mantido igual, só para referência de contexto)
app.delete('/api/ti/itens/:id', authenticateToken, (req, res) => {
    const { id } = req.params;
    db.query('SELECT foto_url FROM ti_checklist_itens WHERE id = ?', [id], (err, results) => {
        const fotoUrl = (results && results.length > 0) ? results[0].foto_url : null;
        db.query('DELETE FROM ti_checklist_itens WHERE id = ?', [id], (delErr, result) => {
            if (delErr) return res.status(500).json({ error: 'Erro ao deletar item.' });
            if (fotoUrl) {
                const filePath = path.join(__dirname, fotoUrl);
                if (fs.existsSync(filePath)) fs.unlink(filePath, () => { });
            }
            res.json({ message: 'Item deletado!' });
        });
    });
});
// Rota PUT: Editar Item (Nome e Foto)
app.put('/api/ti/itens/:id', authenticateToken, uploadTiChecklist.single('foto'), (req, res) => {
    const { id } = req.params;
    const { nome_item, patrimonio, descricao, foto_url_existente } = req.body;

    let foto_url = foto_url_existente;

    if (!nome_item) {
        if (req.file) fs.unlinkSync(req.file.path);
        return res.status(400).json({ error: 'Nome do item é obrigatório.' });
    }

    // Lógica para definir a foto final
    if (req.file) {
        // Se enviou nova foto, usa a nova
        foto_url = path.join('uploads', 'ti_checklist_fotos', req.file.filename).replace(/\\/g, "/");
    } else if (foto_url_existente === 'null' || foto_url_existente === '') {
        // Se o frontend mandou string 'null', significa remover a foto
        foto_url = null;
    }
    // Se não entrou nos ifs acima, mantém a foto_url_existente original

    const query = 'UPDATE ti_checklist_itens SET nome_item = ?, patrimonio = ?, descricao = ?, foto_url = ? WHERE id = ?';

    // Adicionado 'descricao || null' nos parâmetros
    db.query(query, [nome_item, patrimonio || null, descricao || null, foto_url, id], (err, result) => {
        if (err) {
            console.error('Erro ao editar item:', err);
            if (req.file) fs.unlinkSync(req.file.path);
            return res.status(500).json({ error: 'Erro ao editar item.' });
        }
        res.json({ message: 'Item atualizado com sucesso!' });
    });
});

// =============================================================================
// REALIZAR CHECKLIST (SALVAR)
// =============================================================================

// Localização: Por volta da linha 12286 no seu server.js
app.post('/api/ti/checklist/salvar', authenticateToken, uploadChecklistEvidencias.any(), async (req, res) => {
    let dados;
    try {
        dados = req.body.dados ? JSON.parse(req.body.dados) : req.body;
    } catch (e) {
        return res.status(400).json({ error: 'Formato de dados inválido.' });
    }

    const { tipo_id, item_id, realizado_por, respostas, data_referencia } = dados || {};

    if (!tipo_id || !item_id || !respostas) {
        return res.status(400).json({ error: 'Dados incompletos para salvar checklist.' });
    }

    // Formatação da data para MySQL
    let dataRefFormatada = data_referencia ? moment(data_referencia).format('YYYY-MM-DD HH:mm:ss') : null;

    const connection = await db.promise().getConnection();

    try {
        await connection.beginTransaction();

        // --- CORREÇÃO: Adicionado o 8º placeholder (?) para o responsavel_id ---
        const [resultHeader] = await connection.query(
            `INSERT INTO ti_checklist_registros 
            (tipo_id, item_id, realizado_por, data_inicio, data_fim, status_geral, data_referencia, responsavel_id)
             VALUES (?, ?, ?, NOW(), NOW(), 'concluido', ?, ?)`,
            [tipo_id, item_id, realizado_por, dataRefFormatada, realizado_por]
        );

        const registroId = resultHeader.insertId;

        // Processamento das Respostas
        for (const resp of respostas) {
            let defeitosParaSalvar = (resp.status === 'NOK' && resp.defeitos_ids) ? JSON.stringify(resp.defeitos_ids) : null;
            let fotoCaminho = null;

            if (req.files && req.files.length > 0) {
                const arquivo = req.files.find(f => f.fieldname === `foto_${resp.pergunta_id}`);
                if (arquivo) {
                    fotoCaminho = arquivo.path.replace(/\\/g, '/');
                }
            }

            await connection.query(
                `INSERT INTO ti_checklist_respostas 
                (registro_id, pergunta_id, status, defeitos_ids, observacao, foto_url, responsavel_id)
                 VALUES (?, ?, ?, ?, ?, ?, ?)`,
                [registroId, resp.pergunta_id, resp.status, defeitosParaSalvar, resp.observacao || '', fotoCaminho, realizado_por]
            );
        }

        await connection.commit();
        res.status(201).json({ message: 'Checklist salvo com sucesso!', id: registroId });

    } catch (error) {
        await connection.rollback();
        console.error('Erro ao salvar checklist:', error);
        res.status(500).json({ error: 'Erro ao processar checklist: ' + error.message });
    } finally {
        connection.release();
    }
});

/* =================================================================================
   GERENCIAMENTO DE PERGUNTAS
   Tabela: ti_checklist_perguntas (Vinculada a ti_checklist_tipos)
   ================================================================================= */

// LISTAR (GET)
app.get('/api/ti/perguntas/:tipoId', authenticateToken, (req, res) => {
    const { tipoId } = req.params;
    // CORREÇÃO: Nome da tabela 'ti_checklist_perguntas'
    const query = `SELECT * FROM ti_checklist_perguntas WHERE tipo_id = ? ORDER BY id ASC`;

    db.query(query, [tipoId], (err, results) => {
        if (err) return res.status(500).json({ error: 'Erro ao buscar perguntas.' });
        res.json(results);
    });
});

// CRIAR (POST)
app.post('/api/ti/perguntas', authenticateToken, (req, res) => {
    const { tipo_id, pergunta, criado_por } = req.body;

    // CORREÇÃO: Nome da tabela 'ti_checklist_perguntas'
    const query = `INSERT INTO ti_checklist_perguntas (tipo_id, pergunta, criado_por) VALUES (?, ?, ?)`;

    db.query(query, [tipo_id, pergunta, criado_por], (err, result) => {
        if (err) return res.status(500).json({ error: 'Erro ao criar pergunta.' });
        res.status(201).json({ message: 'Pergunta criada!', id: result.insertId });
    });
});

// ATUALIZAR (PUT)
app.put('/api/ti/perguntas/:id', authenticateToken, (req, res) => {
    const { id } = req.params;
    const { pergunta } = req.body;

    // CORREÇÃO: Nome da tabela 'ti_checklist_perguntas'
    const query = `UPDATE ti_checklist_perguntas SET pergunta = ? WHERE id = ?`;

    db.query(query, [pergunta, id], (err, result) => {
        if (err) return res.status(500).json({ error: 'Erro ao atualizar pergunta.' });
        res.json({ message: 'Pergunta atualizada!' });
    });
});

// EXCLUIR (DELETE)
app.delete('/api/ti/perguntas/:id', authenticateToken, (req, res) => {
    const { id } = req.params;
    // CORREÇÃO: Nome da tabela 'ti_checklist_perguntas'
    const query = 'DELETE FROM ti_checklist_perguntas WHERE id = ?';

    db.query(query, [id], (err, result) => {
        if (err) return res.status(500).json({ error: 'Erro ao excluir pergunta.' });
        res.json({ message: 'Pergunta excluída!' });
    });
});

// Rota UNIFICADA: Busca configuração, lista de nomes (para o rodízio) e histórico
app.get('/api/ti/calendario/:id', authenticateToken, async (req, res) => {
    const tipoId = req.params.id;
    let connection;

    console.log(`[API] Buscando dados para o Tipo ID: ${tipoId}`);

    try {
        connection = await db.promise().getConnection();

        // 1. Busca dados do Tipo (CORRIGIDO: usa 'data_criacao' em vez de 'criado_em')
        const [tipos] = await connection.query(`
            SELECT 
                t.id, 
                t.nome_tipo, 
                t.frequencia_dias, 
                t.tipo_checklist, 
                t.data_inicio, 
                t.data_criacao, -- <--- CORREÇÃO AQUI (Era t.criado_em)
                t.foto_url,
                (SELECT COUNT(*) FROM ti_checklist_itens WHERE tipo_id = t.id AND ativo = 1) as total_itens
            FROM ti_checklist_tipos t 
            WHERE t.id = ?
        `, [tipoId]);

        if (tipos.length === 0) {
            connection.release();
            return res.status(404).json({ error: 'Tipo não encontrado.' });
        }

        const tipoInfo = tipos[0];
        const totalItens = tipoInfo.total_itens || 0;

        // 2. BUSCA NOMES NA ORDEM CORRETA (JOIN)
        const [rowsResp] = await connection.query(`
            SELECT tec.nome_responsavel 
            FROM ti_checklist_tipo_responsaveis link
            JOIN ti_checklist_resp_tecnico_tp tec ON link.responsavel_id = tec.id
            WHERE link.tipo_id = ?
            ORDER BY link.ordem ASC
        `, [tipoId]);

        const listaResponsaveis = rowsResp.map(r => r.nome_responsavel);
        console.log('[API] Lista de Responsáveis:', listaResponsaveis);

        // 3. BUSCA HISTÓRICO
        const [historico] = await connection.query(`
            SELECT 
                DATE(r.data_referencia) as data_realizada, 
                COUNT(DISTINCT r.item_id) as itens_feitos
            FROM ti_checklist_registros r
            WHERE r.tipo_id = ? 
            GROUP BY DATE(r.data_referencia)
        `, [tipoId]);

        const historicoProcessado = historico.map(h => ({
            data_realizada: h.data_realizada,
            itens_checkados: h.itens_feitos,
            is_complete: totalItens > 0 && h.itens_feitos >= totalItens
        }));

        res.json({
            info: {
                ...tipoInfo,
                lista_responsaveis: listaResponsaveis
            },
            historico: historicoProcessado
        });

    } catch (err) {
        console.error('Erro na API /ti/calendario:', err);
        res.status(500).json({ error: 'Erro interno' });
    } finally {
        if (connection) connection.release();
    }
});

// 2. ATUALIZADO: Salvar o Checklist (Agora com item_id e data correta)
app.post('/api/ti/registros', authenticateToken, (req, res) => {
    const { tipo_id, item_id, nome_usuario, cracha, respostas, observacao_geral, data_referencia } = req.body;

    // Usa a data do agendamento (data_referencia) se fornecida, ou a data atual
    // Usamos 'moment' se disponível ou string direta
    const dataRegistro = data_referencia ? data_referencia.substring(0, 10) : new Date();

    const respostasJson = JSON.stringify(respostas);

    const query = `
        INSERT INTO ti_checklist_registros (tipo_id, item_id, nome_usuario, cracha, respostas_json, observacao_geral, data_registro) 
        VALUES (?, ?, ?, ?, ?, ?, ?)
    `;

    db.query(query, [tipo_id, item_id, nome_usuario, cracha, respostasJson, observacao_geral, dataRegistro], (err, result) => {
        if (err) {
            console.error('Erro ao salvar registro:', err);
            return res.status(500).json({ error: 'Erro ao salvar registro.' });
        }
        res.status(201).json({ message: 'Item salvo com sucesso!' });
    });
});

/* =================================================================================
   ROTA: STATUS DOS ITENS (LISTA DE ITENS)
   Verifica qual item já foi feito naquela data específica
   ================================================================================= */
app.get('/api/ti/itens-status/:tipoId', authenticateToken, (req, res) => {
    const { tipoId } = req.params;
    const { data } = req.query; // Recebe a data clicada: '2023-10-27'

    if (!data) return res.status(400).json({ error: 'Data é obrigatória.' });

    const query = `
        SELECT 
            i.id, 
            i.nome_item, 
            i.foto_url, 
            i.descricao,
            -- A mágica acontece aqui: Verifica se existe registro com a data_referencia igual à data clicada
            CASE 
                WHEN r.id IS NOT NULL THEN 'Concluido' 
                ELSE 'Pendente' 
            END as status
        FROM ti_checklist_itens i
        LEFT JOIN ti_checklist_registros r 
            ON i.id = r.item_id 
            AND DATE(r.data_referencia) = ? -- Compara com a data do agendamento
        WHERE i.tipo_id = ? AND i.ativo = 1
        ORDER BY i.nome_item ASC
    `;

    db.query(query, [data, tipoId], (err, results) => {
        if (err) {
            console.error('Erro ao buscar status dos itens:', err);
            return res.status(500).json({ error: 'Erro ao buscar status.' });
        }
        res.json(results);
    });
});

/* ---------------------------------------------------------- Rotas TI - Gerenciar Responsável Técnico */

// 1. Listar Responsáveis Ativos (AGORA COM CRACHÁ E COD_CRACHÁ)
app.get('/api/ti/config/resp-tec', authenticateToken, (req, res) => {
    // Adicionado 'foto_url' na query abaixo
    db.query('SELECT id, nome_responsavel, cracha, cod_cracha, foto_url FROM ti_checklist_resp_tecnico_tp WHERE ativo = 1 ORDER BY nome_responsavel ASC', (err, results) => {
        if (err) {
            console.error('Erro ao buscar responsáveis técnicos:', err);
            return res.status(500).json({ error: 'Erro interno.' });
        }
        res.json(results);
    });
});

// 2. Criar Responsável (COM FOTO)
app.post('/api/ti/config/resp-tec', authenticateToken, uploadTiResp.single('foto'), (req, res) => {
    const { nome_responsavel, cracha, cod_cracha, definido_por } = req.body;
    const foto_url = req.file ? path.join('uploads', 'ti_resp_fotos', req.file.filename).replace(/\\/g, "/") : null;

    if (!nome_responsavel) {
        if (req.file) fs.unlinkSync(req.file.path);
        return res.status(400).json({ error: 'Nome é obrigatório.' });
    }

    const query = 'INSERT INTO ti_checklist_resp_tecnico_tp (nome_responsavel, cracha, cod_cracha, definido_por, foto_url, ativo) VALUES (?, ?, ?, ?, ?, 1)';
    db.query(query, [nome_responsavel, cracha, cod_cracha, definido_por, foto_url], (err, result) => {
        if (err) {
            if (req.file) fs.unlinkSync(req.file.path);
            return res.status(500).json({ error: 'Erro ao salvar.' });
        }
        res.status(201).json({ message: 'Cadastrado com sucesso!', id: result.insertId });
    });
});

// 3. Editar Responsável (COM FOTO)
app.put('/api/ti/config/resp-tec/:id', authenticateToken, uploadTiResp.single('foto'), (req, res) => {
    const { id } = req.params;
    const { nome_responsavel, cracha, cod_cracha, remover_foto } = req.body;

    if (!nome_responsavel) {
        if (req.file) fs.unlinkSync(req.file.path);
        return res.status(400).json({ error: 'Nome é obrigatório.' });
    }

    db.query('SELECT foto_url FROM ti_checklist_resp_tecnico_tp WHERE id = ?', [id], (err, results) => {
        if (err) return res.status(500).json({ error: 'Erro interno.' });

        const oldFotoUrl = (results && results.length > 0) ? results[0].foto_url : null;
        let newFotoUrl = oldFotoUrl;

        if (req.file) {
            newFotoUrl = path.join('uploads', 'ti_resp_fotos', req.file.filename).replace(/\\/g, "/");
            if (oldFotoUrl && fs.existsSync(path.join(__dirname, oldFotoUrl))) {
                fs.unlinkSync(path.join(__dirname, oldFotoUrl));
            }
        } else if (remover_foto === 'true') {
            newFotoUrl = null;
            if (oldFotoUrl && fs.existsSync(path.join(__dirname, oldFotoUrl))) {
                fs.unlinkSync(path.join(__dirname, oldFotoUrl));
            }
        }

        const query = 'UPDATE ti_checklist_resp_tecnico_tp SET nome_responsavel = ?, cracha = ?, cod_cracha = ?, foto_url = ? WHERE id = ?';
        db.query(query, [nome_responsavel, cracha, cod_cracha, newFotoUrl, id], (updateErr, result) => {
            if (updateErr) return res.status(500).json({ error: 'Erro ao atualizar.' });
            res.json({ message: 'Atualizado com sucesso!' });
        });
    });
});

// 4. Deletar Responsável (Mantido igual)
app.delete('/api/ti/config/resp-tec/:id', authenticateToken, (req, res) => {
    const { id } = req.params;
    db.query('UPDATE ti_checklist_resp_tecnico_tp SET ativo = 0 WHERE id = ?', [id], (err, result) => {
        if (err) return res.status(500).json({ error: 'Erro ao deletar.' });
        res.json({ message: 'Removido com sucesso!' });
    });
});

/* =================================================================================
   ROTAS DE INTEGRAÇÃO (PCPCA162) - MÓDULO TI (EQUIPAMENTOS)
   ================================================================================= */

// 1. Buscar TODOS os Setores (Processos)
// URL: /api/pcpca162/ti/setores
app.get('/api/pcpca162/ti/setores', authenticateToken, (req, res) => {
    // Busca valores únicos de 'processo' (que usamos como Setor)
    const query = "SELECT DISTINCT processo FROM PCPCA162 WHERE processo IS NOT NULL AND processo != '' ORDER BY processo";

    db.query(query, (err, results) => {
        if (err) {
            console.error('Erro ao buscar setores (TI):', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }

        // Mapeia o resultado para retornar apenas um array de strings
        const setores = results.map(r => r.processo);
        res.status(200).json({ setores });
    });
});

// 2. Buscar Células baseadas no Setor escolhido
// URL: /api/pcpca162/ti/celulas/:setor
app.get('/api/pcpca162/ti/celulas/:setor', authenticateToken, (req, res) => {
    const { setor } = req.params;

    // Busca valores únicos de 'nome_celula' onde o 'processo' (setor) é igual ao parâmetro
    const query = "SELECT DISTINCT nome_celula FROM PCPCA162 WHERE processo = ? AND nome_celula IS NOT NULL AND nome_celula != '' ORDER BY nome_celula";

    db.query(query, [setor], (err, results) => {
        if (err) {
            console.error('Erro ao buscar células (TI):', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }

        // Mapeia o resultado para retornar apenas um array de strings
        const celulas = results.map(r => r.nome_celula);
        res.status(200).json({ celulas });
    });
});

/* =================================================================================
   CRUD: USUÁRIOS DE EQUIPAMENTOS (TI)
   Tabela: ti_equipamentos_usuarios
   ================================================================================= */

// 1. LISTAR TODOS (GET)
app.get('/api/ti/equipamentos/usuarios', authenticateToken, (req, res) => {
    const query = "SELECT * FROM ti_equipamentos_usuarios ORDER BY nome ASC";

    db.query(query, (err, results) => {
        if (err) {
            console.error('Erro ao buscar usuários de equipamentos:', err);
            return res.status(500).json({ error: 'Erro interno do servidor.' });
        }
        res.status(200).json(results);
    });
});

// 2. CRIAR NOVO (POST)
app.post('/api/ti/equipamentos/usuarios', authenticateToken, (req, res) => {
    const { nome, cracha, cod_cracha, setor, celula, criado_por } = req.body;

    const query = `
        INSERT INTO ti_equipamentos_usuarios 
        (nome, cracha, cod_cracha, setor, celula, criado_por) 
        VALUES (?, ?, ?, ?, ?, ?)
    `;

    db.query(query, [nome, cracha, cod_cracha, setor, celula, criado_por], (err, result) => {
        if (err) {
            console.error('Erro ao criar usuário de equipamento:', err);
            return res.status(500).json({ error: 'Erro ao salvar usuário.' });
        }
        res.status(201).json({ message: 'Usuário criado com sucesso!', id: result.insertId });
    });
});

// 3. ATUALIZAR (PUT)
app.put('/api/ti/equipamentos/usuarios/:id', authenticateToken, (req, res) => {
    const { id } = req.params;
    const { nome, cracha, cod_cracha, setor, celula } = req.body;

    const query = `
        UPDATE ti_equipamentos_usuarios 
        SET nome = ?, cracha = ?, cod_cracha = ?, setor = ?, celula = ?
        WHERE id = ?
    `;

    db.query(query, [nome, cracha, cod_cracha, setor, celula, id], (err, result) => {
        if (err) {
            console.error('Erro ao atualizar usuário de equipamento:', err);
            return res.status(500).json({ error: 'Erro ao atualizar usuário.' });
        }
        res.status(200).json({ message: 'Usuário atualizado com sucesso!' });
    });
});

// 4. EXCLUIR (DELETE)
app.delete('/api/ti/equipamentos/usuarios/:id', authenticateToken, (req, res) => {
    const { id } = req.params;
    const query = "DELETE FROM ti_equipamentos_usuarios WHERE id = ?";

    db.query(query, [id], (err, result) => {
        if (err) {
            console.error('Erro ao excluir usuário de equipamento:', err);
            return res.status(500).json({ error: 'Erro ao excluir usuário.' });
        }
        res.status(200).json({ message: 'Usuário removido com sucesso.' });
    });
});

/* =================================================================================
   CRUD: INVENTÁRIO DE EQUIPAMENTOS (TI)
   Tabela: ti_equipamentos_inventario
   ================================================================================= */

// 1. LISTAR (GET)
app.get('/api/ti/equipamentos/inventario', authenticateToken, (req, res) => {
    const query = "SELECT * FROM ti_equipamentos_inventario ORDER BY nome ASC";
    db.query(query, (err, results) => {
        if (err) {
            console.error('Erro ao buscar inventário:', err);
            return res.status(500).json({ error: 'Erro interno.' });
        }
        res.status(200).json(results);
    });
});

// 2. CRIAR (POST) - Com N° Série e Categoria
app.post('/api/ti/equipamentos/inventario', authenticateToken, uploadInventario.single('foto'), (req, res) => {
    // ADICIONADO: numero_serie, categoria
    const { nome, patrimonio, numero_serie, categoria, precisao, data_aquisicao, criado_por } = req.body;

    let foto_url = null;
    if (req.file) {
        foto_url = `uploads/ti_equipamentos_fotos/${req.file.filename}`;
    }

    const query = `
        INSERT INTO ti_equipamentos_inventario 
        (nome, patrimonio, numero_serie, categoria, precisao, data_aquisicao, foto_url, criado_por) 
        VALUES (?, ?, ?, ?, ?, ?, ?, ?)
    `;

    db.query(query, [nome, patrimonio, numero_serie, categoria, precisao, data_aquisicao, foto_url, criado_por], (err, result) => {
        if (err) {
            console.error('Erro ao salvar equipamento:', err);
            return res.status(500).json({ error: 'Erro ao salvar.' });
        }
        res.status(201).json({ message: 'Equipamento salvo!', id: result.insertId });
    });
});

// 3. ATUALIZAR (PUT) - Com N° Série e Categoria
app.put('/api/ti/equipamentos/inventario/:id', authenticateToken, uploadInventario.single('foto'), (req, res) => {
    const { id } = req.params;
    // ADICIONADO: numero_serie, categoria
    const { nome, patrimonio, numero_serie, categoria, precisao, data_aquisicao, remover_foto } = req.body;

    let novoCaminhoFoto = undefined;

    if (req.file) {
        novoCaminhoFoto = `uploads/ti_equipamentos_fotos/${req.file.filename}`;
    } else if (remover_foto === 'true') {
        novoCaminhoFoto = null;
    }

    let query = "";
    let params = [];

    if (novoCaminhoFoto !== undefined) {
        query = `UPDATE ti_equipamentos_inventario SET nome=?, patrimonio=?, numero_serie=?, categoria=?, precisao=?, data_aquisicao=?, foto_url=? WHERE id=?`;
        params = [nome, patrimonio, numero_serie, categoria, precisao, data_aquisicao, novoCaminhoFoto, id];
    } else {
        query = `UPDATE ti_equipamentos_inventario SET nome=?, patrimonio=?, numero_serie=?, categoria=?, precisao=?, data_aquisicao=? WHERE id=?`;
        params = [nome, patrimonio, numero_serie, categoria, precisao, data_aquisicao, id];
    }

    db.query(query, params, (err, result) => {
        if (err) {
            console.error('Erro ao atualizar equipamento:', err);
            return res.status(500).json({ error: 'Erro ao atualizar.' });
        }
        res.status(200).json({ message: 'Equipamento atualizado!' });
    });
});

// 4. EXCLUIR (DELETE)
app.delete('/api/ti/equipamentos/inventario/:id', authenticateToken, (req, res) => {
    const { id } = req.params;
    const query = "DELETE FROM ti_equipamentos_inventario WHERE id = ?";
    db.query(query, [id], (err, result) => {
        if (err) {
            console.error('Erro ao excluir equipamento:', err);
            return res.status(500).json({ error: 'Erro ao excluir.' });
        }
        res.status(200).json({ message: 'Equipamento removido.' });
    });
});

/* =================================================================================
   CRUD: CATEGORIAS DE EQUIPAMENTOS
   Tabela: ti_equipamentos_categorias
   ================================================================================= */

// 1. LISTAR CATEGORIAS
app.get('/api/ti/equipamentos/categorias', authenticateToken, (req, res) => {
    const query = "SELECT * FROM ti_equipamentos_categorias ORDER BY nome ASC";
    db.query(query, (err, results) => {
        if (err) {
            console.error('Erro ao buscar categorias:', err);
            return res.status(500).json({ error: 'Erro interno.' });
        }
        res.status(200).json(results);
    });
});

// 2. CRIAR CATEGORIA
app.post('/api/ti/equipamentos/categorias', authenticateToken, (req, res) => {
    const { nome, criado_por } = req.body;
    const query = "INSERT INTO ti_equipamentos_categorias (nome, criado_por) VALUES (?, ?)";

    db.query(query, [nome, criado_por], (err, result) => {
        if (err) {
            console.error('Erro ao criar categoria:', err);
            return res.status(500).json({ error: 'Erro ao salvar.' });
        }
        res.status(201).json({ message: 'Categoria criada!', id: result.insertId });
    });
});

// 3. EDITAR CATEGORIA
app.put('/api/ti/equipamentos/categorias/:id', authenticateToken, (req, res) => {
    const { id } = req.params;
    const { nome } = req.body;
    const query = "UPDATE ti_equipamentos_categorias SET nome = ? WHERE id = ?";

    db.query(query, [nome, id], (err, result) => {
        if (err) {
            console.error('Erro ao atualizar categoria:', err);
            return res.status(500).json({ error: 'Erro ao atualizar.' });
        }
        res.status(200).json({ message: 'Categoria atualizada.' });
    });
});

// 4. EXCLUIR CATEGORIA
app.delete('/api/ti/equipamentos/categorias/:id', authenticateToken, (req, res) => {
    const { id } = req.params;
    const query = "DELETE FROM ti_equipamentos_categorias WHERE id = ?";

    db.query(query, [id], (err, result) => {
        if (err) {
            console.error('Erro ao excluir categoria:', err);
            return res.status(500).json({ error: 'Erro ao excluir.' });
        }
        res.status(200).json({ message: 'Categoria excluída.' });
    });
});

/* =================================================================================
   CRUD: MOVIMENTAÇÃO DE EQUIPAMENTOS (EMPRÉSTIMOS)
   Tabela: ti_equipamentos_movimentacao
   ================================================================================= */

// 1. LISTAR MOVIMENTAÇÕES (Com JOIN para pegar nomes)
app.get('/api/ti/equipamentos/movimentacao', authenticateToken, (req, res) => {
    const query = `
        SELECT 
            m.id, 
            m.data_retirada, 
            m.data_devolucao, 
            m.status, 
            m.observacao,
            e.nome AS nome_equipamento, 
            e.patrimonio,
            e.foto_url,
            u.nome AS nome_usuario,
            u.setor
        FROM ti_equipamentos_movimentacao m
        JOIN ti_equipamentos_inventario e ON m.equipamento_id = e.id
        JOIN ti_equipamentos_usuarios u ON m.usuario_id = u.id
        ORDER BY m.status DESC, m.data_retirada DESC
    `;

    db.query(query, (err, results) => {
        if (err) {
            console.error('Erro ao buscar movimentações:', err);
            return res.status(500).json({ error: 'Erro interno.' });
        }
        res.status(200).json(results);
    });
});

// 2. REGISTRAR SAÍDA (Novo Empréstimo)
app.post('/api/ti/equipamentos/movimentacao', authenticateToken, (req, res) => {
    const { equipamento_id, usuario_id, observacao, criado_por } = req.body;

    // Opcional: Verificar se o equipamento já não está em uso antes de emprestar

    const query = `
        INSERT INTO ti_equipamentos_movimentacao 
        (equipamento_id, usuario_id, observacao, status, criado_por) 
        VALUES (?, ?, ?, 'EM USO', ?)
    `;

    db.query(query, [equipamento_id, usuario_id, observacao, criado_por], (err, result) => {
        if (err) {
            console.error('Erro ao registrar saída:', err);
            return res.status(500).json({ error: 'Erro ao salvar.' });
        }
        res.status(201).json({ message: 'Saída registrada!', id: result.insertId });
    });
});

// 3. REGISTRAR DEVOLUÇÃO (Atualizar data_devolucao e status)
app.put('/api/ti/equipamentos/movimentacao/devolver/:id', authenticateToken, (req, res) => {
    const { id } = req.params;
    const dataDevolucao = new Date(); // Pega data/hora atual do servidor

    const query = `
        UPDATE ti_equipamentos_movimentacao 
        SET status = 'DEVOLVIDO', data_devolucao = ? 
        WHERE id = ?
    `;

    db.query(query, [dataDevolucao, id], (err, result) => {
        if (err) {
            console.error('Erro ao registrar devolução:', err);
            return res.status(500).json({ error: 'Erro ao devolver.' });
        }
        res.status(200).json({ message: 'Equipamento devolvido com sucesso!' });
    });
});

/* =================================================================================
   GERENCIAMENTO DE DEFEITOS
   Tabela: ti_checklist_defeitos (Vinculada a ti_checklist_perguntas)
   ================================================================================= */

// LISTAR (GET)
app.get('/api/ti/defeitos', authenticateToken, (req, res) => {
    const { pergunta_id } = req.query;

    // CORREÇÃO: Joins com 'ti_checklist_defeitos' e 'ti_checklist_perguntas'
    let query = `
        SELECT d.*, p.pergunta 
        FROM ti_checklist_defeitos d
        JOIN ti_checklist_perguntas p ON d.pergunta_id = p.id
    `;
    const params = [];

    if (pergunta_id) {
        query += ` WHERE d.pergunta_id = ?`;
        params.push(pergunta_id);
    }
    query += ` ORDER BY d.nome_defeito ASC`;

    db.query(query, params, (err, results) => {
        if (err) return res.status(500).json({ error: 'Erro ao buscar defeitos.' });
        res.json(results);
    });
});

// CRIAR (POST)
app.post('/api/ti/defeitos', authenticateToken, (req, res) => {
    const { pergunta_id, nome, criado_por } = req.body;

    // CORREÇÃO: Tabela 'ti_checklist_defeitos'
    const query = `INSERT INTO ti_checklist_defeitos (pergunta_id, nome_defeito, criado_por) VALUES (?, ?, ?)`;

    db.query(query, [pergunta_id, nome, criado_por], (err, result) => {
        if (err) return res.status(500).json({ error: 'Erro ao criar defeito.' });
        res.status(201).json({ message: 'Defeito criado!', id: result.insertId });
    });
});

// ATUALIZAR (PUT)
app.put('/api/ti/defeitos/:id', authenticateToken, (req, res) => {
    const { id } = req.params;
    const { nome } = req.body;

    // CORREÇÃO: Tabela 'ti_checklist_defeitos'
    const query = `UPDATE ti_checklist_defeitos SET nome_defeito = ? WHERE id = ?`;

    db.query(query, [nome, id], (err, result) => {
        if (err) return res.status(500).json({ error: 'Erro ao atualizar defeito.' });
        res.json({ message: 'Defeito atualizado!' });
    });
});

// EXCLUIR (DELETE)
app.delete('/api/ti/defeitos/:id', authenticateToken, (req, res) => {
    const { id } = req.params;
    // CORREÇÃO: Tabela 'ti_checklist_defeitos'
    const query = 'DELETE FROM ti_checklist_defeitos WHERE id = ?';

    db.query(query, [id], (err, result) => {
        if (err) return res.status(500).json({ error: 'Erro ao excluir defeito.' });
        res.json({ message: 'Defeito excluído!' });
    });
});

// Rota de Importação Simplificada (Armazena JSON puro)
app.post('/api/pcpca162/import', authenticateToken, async (req, res) => {
    // O Flutter envia: { "data": [ { "Coluna A": "Valor", "Coluna B": "Valor" }, ... ] }
    const { data } = req.body;

    // Tenta pegar o ID do usuário do token (se o middleware popular req.user)
    const userId = req.user ? req.user.id : null;

    if (!data || !Array.isArray(data) || data.length === 0) {
        return res.status(400).json({ error: 'Nenhum dado válido recebido.' });
    }

    // Usa o pool de conexões existente 'db'
    const connection = await db.promise().getConnection();

    try {
        await connection.beginTransaction();

        // Opcional: Se quiser limpar a tabela antes de cada importação nova, descomente:
        // await connection.query('TRUNCATE TABLE upload_pcpca162');

        const query = `
            INSERT INTO upload_pcpca162 (dados_planilha, importado_por)
            VALUES (?, ?)
        `;

        for (const row of data) {
            // Converte a linha inteira do Excel para uma string JSON
            const jsonRow = JSON.stringify(row);

            // Insere no banco: JSON + ID do Usuário
            await connection.query(query, [jsonRow, userId]);
        }

        await connection.commit();
        res.status(201).json({
            message: 'Importação concluída com sucesso!',
            total: data.length
        });

    } catch (error) {
        await connection.rollback();
        console.error('[API upload_pcpca162] Erro:', error);
        res.status(500).json({ error: 'Erro ao salvar dados.', details: error.message });
    } finally {
        connection.release(); // Libera a conexão para o pool
    }
});

// ==========================================
// MÓDULO: MELHORIA CONTINUA - PERFORMANCE
// ==========================================

// --- 1. SETORES ---

// Listar todos os setores
app.get('/api/melhoria_performance/setores', authenticateToken, (req, res) => {
    db.query('SELECT * FROM melhoria_performance_setores ORDER BY nome_setor', (err, results) => {
        if (err) return res.status(500).json({ error: err.message });
        res.json(results);
    });
});
// Criar novo setor (com validação)
app.post('/api/melhoria_performance/setores', authenticateToken, (req, res) => {
    const { nome_setor } = req.body;
    db.query('INSERT INTO melhoria_performance_setores (nome_setor) VALUES (?)', [nome_setor.toUpperCase()], (err, results) => {
        if (err) return res.status(500).json({ error: err.message });
        res.status(201).json({ id: results.insertId });
    });
});
// Atualizar nome do setor
app.put('/api/melhoria_performance/setores/:id', authenticateToken, (req, res) => {
    const { id } = req.params;
    const { nome_setor } = req.body;
    const query = 'UPDATE melhoria_performance_setores SET nome_setor = ? WHERE id = ?';
    db.query(query, [nome_setor.toUpperCase(), id], (err, results) => {
        if (err) return res.status(500).json({ error: err.message });
        res.json({ message: 'Setor atualizado com sucesso!' });
    });
});
// Excluir setor (cascata limpa células e cadastros)
app.delete('/api/melhoria_performance/setores/:id', authenticateToken, (req, res) => {
    const { id } = req.params;
    const query = 'DELETE FROM melhoria_performance_setores WHERE id = ?';
    db.query(query, [id], (err, results) => {
        if (err) return res.status(500).json({ error: err.message });
        res.json({ message: 'Setor removido com sucesso!' });
    });
});



// Listar células vinculadas
app.get('/api/melhoria_performance/celulas', authenticateToken, (req, res) => {
    const query = `
        SELECT c.*, s.nome_setor 
        FROM melhoria_performance_celulas c
        INNER JOIN melhoria_performance_setores s ON c.id_setor = s.id
        ORDER BY s.nome_setor, c.nome_celula`;
    db.query(query, (err, results) => {
        if (err) return res.status(500).json({ error: err.message });
        res.json(results);
    });
});

// Criar nova célula individual
app.post('/api/melhoria_performance/celulas', authenticateToken, (req, res) => {
    const { id_setor, nome_celula } = req.body;
    db.query('INSERT INTO melhoria_performance_celulas (id_setor, nome_celula) VALUES (?, ?)',
        [id_setor, nome_celula.toUpperCase()], (err, results) => {
            if (err) return res.status(500).json({ error: err.message });
            res.json({ message: 'Célula criada!', id: results.insertId });
        });
});
// Editar nome da célula
app.put('/api/melhoria_performance/celulas/:id', authenticateToken, (req, res) => {
    const { nome_celula } = req.body;
    db.query('UPDATE melhoria_performance_celulas SET nome_celula = ? WHERE id = ?', [nome_celula.toUpperCase(), req.params.id], (err) => {
        if (err) return res.status(500).json({ error: err.message });
        res.json({ message: 'Célula atualizada!' });
    });
});
// Excluir célula
app.delete('/api/melhoria_performance/celulas/:id', authenticateToken, (req, res) => {
    db.query('DELETE FROM melhoria_performance_celulas WHERE id = ?', [req.params.id], (err) => {
        if (err) return res.status(500).json({ error: err.message });
        res.json({ message: 'Célula e turnos removidos!' });
    });
});


// Criar ou atualizar vínculo individual (Upsert)
app.post('/api/melhoria_performance/cadastro_completo', authenticateToken, (req, res) => {
    const { id_setor, id_celula, nome_turno, nome_gerente, email_gerente, nome_coordenador, nome_lider, nome_predio } = req.body;
    const query = `
        INSERT INTO melhoria_performance_cadastro 
        (id_setor, id_celula, nome_turno, nome_gerente, email_gerente, nome_coordenador, nome_lider, nome_predio) 
        VALUES (?, ?, ?, ?, ?, ?, ?, ?) 
        ON DUPLICATE KEY UPDATE 
        nome_gerente = VALUES(nome_gerente), 
        email_gerente = VALUES(email_gerente),
        nome_coordenador = VALUES(nome_coordenador), 
        nome_lider = VALUES(nome_lider),
        nome_predio = VALUES(nome_predio)`;

    db.query(query, [
        id_setor,
        id_celula,
        nome_turno.toUpperCase(),
        nome_gerente.toUpperCase(),
        email_gerente ? email_gerente.toLowerCase() : null,
        nome_coordenador.toUpperCase(),
        nome_lider.toUpperCase(),
        nome_predio ? nome_predio.toUpperCase() : null
    ], (err) => {
        if (err) return res.status(500).json({ error: err.message });
        res.json({ message: 'Cadastro finalizado com sucesso!' });
    });
});
// Editar vínculo (Turno/Gerente) e Nome da Célula
// 2. ROTA DE EDIÇÃO INDIVIDUAL (Ajustada para email_gerente)
app.put('/api/melhoria_performance/cadastro_completo/:id', authenticateToken, (req, res) => {
    const { id } = req.params;
    const { nome_turno, nome_gerente, email_gerente, nome_coordenador, nome_lider, nome_predio } = req.body;

    const query = `
        UPDATE melhoria_performance_cadastro 
        SET nome_turno = ?, nome_gerente = ?, email_gerente = ?, nome_coordenador = ?, nome_lider = ?, nome_predio = ?
        WHERE id = ?`;

    db.query(query, [
        nome_turno.toUpperCase(),
        nome_gerente.toUpperCase(),
        email_gerente ? email_gerente.toLowerCase() : null,
        nome_coordenador.toUpperCase(),
        nome_lider.toUpperCase(),
        nome_predio ? nome_predio.toUpperCase() : null,
        id
    ], (err) => {
        if (err) return res.status(500).json({ error: err.message });
        res.json({ message: 'Registro atualizado!' });
    });
});
// 3. ROTA DE EDIÇÃO EM MASSA (Ajustada para incluir email_gerente na whitelist)
// Rota para edição direta na célula da tabela (Backend)
app.put('/api/melhoria_performance/bulk_update_coluna', authenticateToken, (req, res) => {
    const { ids, coluna, novo_valor } = req.body;

    // 1. Whitelist: Adicione 'nome_celula' e 'nome_predio' aqui
    const colunasPermitidas = ['nome_gerente', 'email_gerente', 'nome_coordenador', 'nome_lider', 'nome_turno', 'nome_predio', 'nome_celula'];

    if (!colunasPermitidas.includes(coluna)) {
        return res.status(400).json({ error: `A coluna '${coluna}' não pode ser editada.` });
    }

    if (!ids || !Array.isArray(ids) || ids.length === 0) {
        return res.status(400).json({ error: 'Nenhum registro selecionado.' });
    }

    // Formatação
    let valorFormatado = novo_valor;
    if (typeof novo_valor === 'string') {
        valorFormatado = coluna === 'email_gerente' ? novo_valor.toLowerCase() : novo_valor.toUpperCase();
    }

    // --- CORREÇÃO: Lógica Especial para Nome da Célula ---
    if (coluna === 'nome_celula') {
        const queryCelula = `
            UPDATE melhoria_performance_celulas c
            INNER JOIN melhoria_performance_cadastro cad ON c.id = cad.id_celula
            SET c.nome_celula = ?
            WHERE cad.id IN (?)
        `;
        
        db.query(queryCelula, [valorFormatado, ids], (err, results) => {
            if (err) return res.status(500).json({ error: err.message });
            res.json({ message: `Nome da célula atualizado com sucesso!` });
        });
        return; // IMPORTANTE: Encerra aqui para não rodar a query padrão abaixo
    }

    // Lógica Padrão para as outras colunas
    const query = `UPDATE melhoria_performance_cadastro SET ${coluna} = ? WHERE id IN (?)`;

    db.query(query, [valorFormatado, ids], (err, results) => {
        if (err) return res.status(500).json({ error: err.message });
        res.json({ message: `Atualizado com sucesso!` });
    });
});
// Excluir vínculo final
// Rota para excluir cadastro e a célula correspondente (caso não haja outros turnos)
app.delete('/api/melhoria_performance/cadastro_completo/:id', authenticateToken, async (req, res) => {
    const { id } = req.params;
    const connection = await db.promise().getConnection();

    try {
        await connection.beginTransaction();

        // 1. Identifica o id_celula associado a este cadastro antes de deletar
        const [rows] = await connection.query(
            'SELECT id_celula FROM melhoria_performance_cadastro WHERE id = ?',
            [id]
        );

        if (rows.length === 0) {
            connection.release();
            return res.status(404).json({ error: 'Registro de cadastro não encontrado.' });
        }

        const idCelula = rows[0].id_celula;

        // 2. Remove o registro da tabela de cadastro (hierarquia/vínculo)
        await connection.query('DELETE FROM melhoria_performance_cadastro WHERE id = ?', [id]);

        // 3. Verifica se esta célula ainda é utilizada por algum outro turno ou registro
        const [usageRows] = await connection.query(
            'SELECT COUNT(*) as total FROM melhoria_performance_cadastro WHERE id_celula = ?',
            [idCelula]
        );

        // 4. Se a contagem for zero, a célula não tem mais utilidade e pode ser removida
        if (usageRows[0].total === 0) {
            await connection.query('DELETE FROM melhoria_performance_celulas WHERE id = ?', [idCelula]);
        }

        await connection.commit();
        res.json({ message: 'Vínculo e célula removidos com sucesso!' });

    } catch (err) {
        await connection.rollback();
        console.error("Erro na transação de exclusão:", err);
        res.status(500).json({ error: 'Erro ao processar a exclusão no banco de dados.' });
    } finally {
        connection.release();
    }
});

// 1. ROTA DE CADASTRO EM LOTE (Ajustada para email_gerente)
app.post('/api/melhoria_performance/cadastro_lote', authenticateToken, async (req, res) => {
    const { id_setor, nome_turno, nome_gerente, email_gerente, nome_predio, dados_celulas } = req.body;
    const connection = await db.promise().getConnection();

    try {
        await connection.beginTransaction();
        for (const item of dados_celulas) {
            await connection.query(
                'INSERT IGNORE INTO melhoria_performance_celulas (id_setor, nome_celula) VALUES (?, ?)',
                [id_setor, item.nome.toUpperCase()]
            );

            const [celRows] = await connection.query(
                'SELECT id FROM melhoria_performance_celulas WHERE id_setor = ? AND nome_celula = ?',
                [id_setor, item.nome.toUpperCase()]
            );

            if (celRows.length === 0) continue;
            const celulaId = celRows[0].id;

            await connection.query(
                `INSERT INTO melhoria_performance_cadastro 
                (id_setor, id_celula, nome_turno, nome_gerente, email_gerente, nome_coordenador, nome_lider, nome_predio) 
                VALUES (?, ?, ?, ?, ?, ?, ?, ?) 
                ON DUPLICATE KEY UPDATE 
                nome_gerente = VALUES(nome_gerente), 
                email_gerente = VALUES(email_gerente),
                nome_coordenador = VALUES(nome_coordenador), 
                nome_lider = VALUES(nome_lider),
                nome_predio = VALUES(nome_predio)`,
                [
                    id_setor, celulaId, nome_turno.toUpperCase(),
                    nome_gerente.toUpperCase(), email_gerente.toLowerCase(),
                    item.nome_coordenador.toUpperCase(), item.nome_lider.toUpperCase(),
                    nome_predio ? nome_predio.toUpperCase() : null
                ]
            );
        }
        await connection.commit();
        res.json({ message: 'Lote processado com sucesso!' });
    } catch (err) {
        await connection.rollback();
        res.status(500).json({ error: err.message });
    } finally {
        connection.release();
    }
});
// Atualizar gerente em lote para múltiplos IDs de cadastro
app.put('/api/melhoria_performance/editar_gerente_lote', authenticateToken, (req, res) => {
    const { ids, novo_gerente } = req.body;
    if (!ids || !Array.isArray(ids) || ids.length === 0) {
        return res.status(400).json({ error: 'Nenhum registro selecionado.' });
    }
    const query = 'UPDATE melhoria_performance_cadastro SET nome_gerente = ? WHERE id IN (?)';
    db.query(query, [novo_gerente.trim().toUpperCase(), ids], (err, results) => {
        if (err) return res.status(500).json({ error: err.message });
        res.json({ message: `${results.affectedRows} registros atualizados!` });
    });
});
// Listar cadastros completos (Ajustado para ler texto direto)
app.get('/api/melhoria_performance/cadastro_completo', authenticateToken, (req, res) => {
    const query = `
        SELECT 
            cad.id, s.id AS id_setor, s.nome_setor, cel.id AS id_celula, cel.nome_celula,
            cad.nome_turno, cad.nome_gerente, cad.email_gerente, cad.nome_coordenador, 
            cad.nome_lider, cad.nome_predio, cad.atualizado_em
        FROM melhoria_performance_cadastro cad
        INNER JOIN melhoria_performance_setores s ON cad.id_setor = s.id
        INNER JOIN melhoria_performance_celulas cel ON cad.id_celula = cel.id
        ORDER BY s.nome_setor, cel.nome_celula, cad.nome_turno`;

    db.query(query, (err, results) => {
        if (err) return res.status(500).json({ error: err.message });
        res.json(results);
    });
});


// 1. ROTA GET METAS (CORRIGIDA: Mês opcional)
// =================================================================
// 1. Listar Metas (CORRIGIDA: Mês opcional para permitir carga anual)
app.get('/api/melhoria_performance/metas', authenticateToken, (req, res) => {
    const { mes, ano } = req.query;

    if (!ano) {
        return res.status(400).json({ error: 'O parâmetro Ano é obrigatório.' });
    }

    // A Query começa filtrando APENAS pelo ano
    let query = `
        SELECT p.*, i.nome_indicador
        FROM melhoria_performance_metas p
        JOIN melhoria_performance_indicadores i ON p.id_indicador = i.id
        WHERE p.ano = ?
    `;
    
    const params = [ano];

    // SÓ adiciona "AND p.mes = ?" se o mês realmente foi enviado pelo Flutter.
    // Se o Flutter mandar apenas ?ano=2025, o código ignora o if abaixo e traz o ano todo.
    if (mes && mes !== 'null' && mes !== 'undefined') {
        query += ` AND p.mes = ?`;
        params.push(mes);
    }

    query += ` ORDER BY p.nome_setor ASC, p.nome_celula ASC`;

    db.query(query, params, (err, results) => {
        if (err) return res.status(500).json({ error: 'Erro ao buscar metas.' });
        res.json(results);
    });
});
// 2. Criar Meta Manual (Recebe nomes em vez de IDs)
app.post('/api/melhoria_performance/metas', authenticateToken, (req, res) => {
    const { metas } = req.body;

    if (!metas || !Array.isArray(metas) || metas.length === 0) {
        return res.status(400).json({ error: 'Nenhum dado enviado.' });
    }

    // MAPEAMENTO CORRIGIDO: Garante que os valores de mes e ano sejam capturados do JSON
    const values = metas.map(m => [
        m.nome_setor,
        m.nome_celula,
        m.nome_turno,
        m.id_indicador,
        m.valor_meta,
        m.mes, // Campo que estava chegando como 0
        m.ano  // Campo que estava chegando como 0
    ]);

    const query = `
        INSERT INTO melhoria_performance_metas 
        (nome_setor, nome_celula, nome_turno, id_indicador, valor_meta, mes, ano) 
        VALUES ? 
        ON DUPLICATE KEY UPDATE valor_meta = VALUES(valor_meta)
    `;

    db.query(query, [values], (err) => {
        if (err) {
            console.error("Erro SQL ao salvar metas:", err);
            return res.status(500).json({ error: err.message });
        }
        res.status(201).json({ message: 'Metas processadas com sucesso!' });
    });
});
// 3. Editar Meta
app.put('/api/melhoria_performance/metas/:id', authenticateToken, (req, res) => {
    const { id } = req.params;
    const { nome_setor, nome_celula, id_indicador, valor_meta } = req.body;

    const query = `
        UPDATE melhoria_performance_metas 
        SET nome_setor = ?, nome_celula = ?, id_indicador = ?, valor_meta = ? 
        WHERE id = ?
    `;

    db.query(query, [nome_setor, nome_celula, id_indicador, valor_meta, id], (err, result) => {
        if (err) {
            console.error("Erro ao atualizar meta:", err);
            return res.status(500).json({ error: 'Erro ao atualizar no banco.' });
        }
        if (result.affectedRows === 0) return res.status(404).json({ error: 'Meta não encontrada.' });
        res.json({ message: 'Meta atualizada com sucesso!' });
    });
});
// 4. Deletar Meta
app.delete('/api/melhoria_performance/metas/:id', authenticateToken, (req, res) => {
    const { id } = req.params;
    db.query('DELETE FROM melhoria_performance_metas WHERE id = ?', [id], (err, result) => {
        if (err) return res.status(500).json({ error: 'Erro ao deletar registro.' });
        res.json({ message: 'Removido com sucesso!' });
    });
});
// Rota para deletar METAS em lote
// Rota para deletar METAS em lote (Múltiplas células, turnos, meses e anos)
app.delete('/api/melhoria_performance/metas_lote', authenticateToken, (req, res) => {
    const { nome_setor, nomes_celulas, nomes_turnos, ids_indicadores, meses, anos } = req.body;

    // Validação de segurança
    if (!nome_setor || !nomes_celulas || !nomes_turnos || !ids_indicadores || !meses || !anos) {
        return res.status(400).json({ error: 'Parâmetros insuficientes para exclusão em lote.' });
    }

    // Query SQL com cláusula IN para deletar múltiplos registros de uma vez
    const query = `
        DELETE FROM melhoria_performance_metas 
        WHERE nome_setor = ? 
          AND nome_celula IN (?) 
          AND nome_turno IN (?) 
          AND id_indicador IN (?) 
          AND mes IN (?) 
          AND ano IN (?)
    `;

    db.query(query, [nome_setor, nomes_celulas, nomes_turnos, ids_indicadores, meses, anos], (err, result) => {
        if (err) {
            console.error("Erro SQL ao deletar metas em lote:", err);
            return res.status(500).json({ error: 'Erro interno ao remover registros.' });
        }
        res.json({ 
            message: 'Limpeza de metas realizada com sucesso!', 
            registros_removidos: result.affectedRows 
        });
    });
});



// Rota GET: Listar Pesos (CORRIGIDA: Mês opcional)
app.get('/api/melhoria_performance/pesos', authenticateToken, (req, res) => {
    const { mes, ano } = req.query;

    if (!ano) {
        return res.status(400).json({ error: 'O parâmetro Ano é obrigatório.' });
    }

    let query = `
        SELECT p.id, p.nome_setor, p.nome_celula, p.nome_turno, p.id_indicador, p.valor_peso, p.mes, p.ano, i.nome_indicador
        FROM melhoria_performance_pesos p
        JOIN melhoria_performance_indicadores i ON p.id_indicador = i.id
        WHERE p.ano = ?
    `;

    const params = [ano];

    if (mes && mes !== 'null' && mes !== 'undefined') {
        query += ` AND p.mes = ?`;
        params.push(mes);
    }

    query += ` ORDER BY p.nome_setor ASC, p.nome_celula ASC`;

    db.query(query, params, (err, results) => {
        if (err) return res.status(500).json({ error: 'Erro ao buscar pesos.' });
        res.json(results);
    });
});

app.get('/api/melhoria_performance/pesos/matriz', authenticateToken, (req, res) => {
    const query = `
        SELECT DISTINCT
            p.id, 
            p.nome_setor, 
            p.nome_celula, 
            p.nome_turno, 
            p.id_indicador, 
            p.valor_peso, 
            p.mes,
            p.ano,
            i.nome_indicador
        FROM melhoria_performance_pesos p
        INNER JOIN melhoria_performance_gerente_celulas gc 
            ON p.nome_setor = gc.nome_setor 
            AND p.nome_celula = gc.nome_celula
            AND p.nome_turno = gc.nome_turno -- Filtro por turno adicionado
        JOIN melhoria_performance_indicadores i 
            ON p.id_indicador = i.id
        ORDER BY p.ano DESC, p.mes DESC, p.nome_setor ASC, p.nome_celula ASC
    `;
    db.query(query, (err, results) => {
        if (err) return res.status(500).json({ error: err.message });
        res.json(results);
    });
});
// 2. ROTA POST: Criar ou Atualizar (Upsert) incluindo Mês e Ano
app.post('/api/melhoria_performance/pesos', authenticateToken, (req, res) => {
    const { pesos } = req.body; // O Flutter envia {'pesos': [...]}
    if (!pesos || !Array.isArray(pesos)) return res.status(400).json({ error: 'Dados inválidos' });

    const values = pesos.map(p => [p.nome_setor, p.nome_celula, p.nome_turno, p.id_indicador, p.valor_peso, p.mes, p.ano]);
    const query = `INSERT INTO melhoria_performance_pesos (nome_setor, nome_celula, nome_turno, id_indicador, valor_peso, mes, ano) 
                   VALUES ? ON DUPLICATE KEY UPDATE valor_peso = VALUES(valor_peso)`;

    db.query(query, [values], (err) => {
        if (err) return res.status(500).json({ error: err.message });
        res.status(201).json({ message: 'Salvo com sucesso' });
    });
});
// 3. ROTA PUT: Editar peso individualmente por ID
app.put('/api/melhoria_performance/pesos/:id', authenticateToken, (req, res) => {
    const { id } = req.params;
    const { nome_setor, nome_celula, nome_turno, id_indicador, valor_peso, mes, ano } = req.body;

    if (!nome_setor || !nome_celula || !nome_turno || !id_indicador || valor_peso === undefined || !mes || !ano) {
        return res.status(400).json({ error: 'Campos obrigatórios ausentes para edição.' });
    }

    const query = `
        UPDATE melhoria_performance_pesos 
        SET nome_setor = ?, 
            nome_celula = ?, 
            nome_turno = ?, 
            id_indicador = ?, 
            valor_peso = ?,
            mes = ?,
            ano = ?
        WHERE id = ?
    `;

    db.query(query, [nome_setor, nome_celula, nome_turno, id_indicador, valor_peso, mes, ano, id], (err, result) => {
        if (err) {
            console.error("Erro SQL ao editar peso:", err);
            return res.status(500).json({ error: 'Erro ao atualizar registro no banco.' });
        }
        if (result.affectedRows === 0) return res.status(404).json({ error: 'Peso não encontrado.' });
        res.json({ message: 'Registro atualizado com sucesso!' });
    });
});
// 4. ROTA DELETE: Remover peso
app.delete('/api/melhoria_performance/pesos/:id', authenticateToken, (req, res) => {
    const { id } = req.params;

    db.query('DELETE FROM melhoria_performance_pesos WHERE id = ?', [id], (err, result) => {
        if (err) {
            console.error("Erro ao deletar peso:", err);
            return res.status(500).json({ error: 'Não foi possível excluir o peso.' });
        }
        res.json({ message: 'Registro removido com sucesso!' });
    });
});


// Rota para deletar PESOS em lote (Corrigida para aceitar múltiplos indicadores)
app.delete('/api/melhoria_performance/pesos_lote', authenticateToken, (req, res) => {
    // O Flutter envia 'id_indicador' como uma lista de IDs [1, 2, 3...]
    const { nome_setor, nomes_celulas, nomes_turnos, id_indicador, meses, anos } = req.body;

    // Validação: Verifica se todos os arrays e campos necessários existem
    if (!nome_setor || !nomes_celulas || !nomes_turnos || !id_indicador || !meses || !anos) {
        return res.status(400).json({ error: 'Parâmetros insuficientes para exclusão em lote.' });
    }

    // SQL utilizando IN (?) para todas as listas, incluindo id_indicador
    const query = `
        DELETE FROM melhoria_performance_pesos 
        WHERE nome_setor = ? 
          AND nome_celula IN (?) 
          AND nome_turno IN (?) 
          AND id_indicador IN (?) 
          AND mes IN (?) 
          AND ano IN (?)
    `;

    db.query(query, [nome_setor, nomes_celulas, nomes_turnos, id_indicador, meses, anos], (err, result) => {
        if (err) {
            console.error("Erro SQL ao deletar pesos em lote:", err);
            return res.status(500).json({ error: 'Erro interno ao remover registros.' });
        }
        res.json({ 
            message: 'Limpeza de pesos realizada com sucesso!', 
            registros_removidos: result.affectedRows 
        });
    });
});


/* ========================================================== */
/* ROTAS DE GERENCIAR PORCENTAGEM (Corrigidas)                */
/* ========================================================== */

// 1. ROTA GET: Busca Porcentagens (CORRIGIDA: Mês opcional)
app.get('/api/melhoria_performance/porcentagens', authenticateToken, (req, res) => {
    const { mes, ano } = req.query;

    if (!ano) {
        return res.status(400).json({ error: 'O parâmetro Ano é obrigatório.' });
    }

    let query = `
        SELECT p.id, p.nome_setor, p.nome_celula, p.nome_turno, p.id_indicador, 
               p.valor_porcentagem, p.mes, p.ano, i.nome_indicador
        FROM melhoria_performance_porcentagens p
        JOIN melhoria_performance_indicadores i ON p.id_indicador = i.id
        WHERE p.ano = ?
    `;

    const params = [ano];

    if (mes && mes !== 'null' && mes !== 'undefined') {
        query += ` AND p.mes = ?`;
        params.push(mes);
    }

    query += ` ORDER BY p.nome_setor ASC, p.nome_celula ASC`;

    db.query(query, params, (err, results) => {
        if (err) {
            console.error("Erro ao buscar porcentagens:", err);
            return res.status(500).json({ error: 'Erro ao filtrar porcentagens.' });
        }
        res.json(results);
    });
});

// 2. ROTA POST: Salva dados na tabela de PORCENTAGENS
app.post('/api/melhoria_performance/porcentagens', authenticateToken, (req, res) => {
    const { porcentagens } = req.body;
    
    if (!porcentagens || !Array.isArray(porcentagens) || porcentagens.length === 0) {
        return res.status(400).json({ error: 'Dados inválidos ou lista vazia.' });
    }

    const values = porcentagens.map(p => [
        p.nome_setor, 
        p.nome_celula, 
        p.nome_turno, 
        p.id_indicador, 
        p.valor_porcentagem, 
        p.mes, 
        p.ano
    ]);

    // CORREÇÃO CRÍTICA: Garantir que o INSERT seja na tabela correta
    const query = `
        INSERT INTO melhoria_performance_porcentagens 
        (nome_setor, nome_celula, nome_turno, id_indicador, valor_porcentagem, mes, ano) 
        VALUES ? 
        ON DUPLICATE KEY UPDATE valor_porcentagem = VALUES(valor_porcentagem)
    `;

    db.query(query, [values], (err) => {
        if (err) {
            console.error("Erro SQL ao salvar porcentagens:", err);
            return res.status(500).json({ error: err.message });
        }
        res.status(201).json({ message: 'Lote processado com sucesso' });
    });
});
// 3. EDITAR INDIVIDUALMENTE (Pelo ID)
app.put('/api/melhoria_performance/porcentagens/:id', authenticateToken, (req, res) => {
    const { id } = req.params;
    const { nome_setor, nome_celula, nome_turno, id_indicador, valor_porcentagem } = req.body;

    const query = `
        UPDATE melhoria_performance_porcentagens 
        SET nome_setor = ?, nome_celula = ?, nome_turno = ?, id_indicador = ?, valor_porcentagem = ? 
        WHERE id = ?
    `;

    db.query(query, [nome_setor, nome_celula, nome_turno, id_indicador, valor_porcentagem, id], (err, result) => {
        if (err) return res.status(500).json({ error: 'Erro ao atualizar.' });
        res.json({ message: 'Atualizado com sucesso!' });
    });
});
// 3. ROTA DELETE (Lote): Apaga da tabela de PORCENTAGENS
app.delete('/api/melhoria_performance/porcentagens_lote', authenticateToken, (req, res) => {
    const { nome_setor, nomes_celulas, nomes_turnos, ids_indicadores, meses, anos } = req.body;

    if (!nome_setor || !nomes_celulas || !nomes_turnos || !ids_indicadores || !meses || !anos) {
        return res.status(400).json({ error: 'Parâmetros insuficientes.' });
    }

    // CORREÇÃO CRÍTICA: Garantir que o DELETE seja na tabela correta
    const query = `
        DELETE FROM melhoria_performance_porcentagens 
        WHERE nome_setor = ? 
          AND nome_celula IN (?) 
          AND nome_turno IN (?) 
          AND id_indicador IN (?) 
          AND mes IN (?) 
          AND ano IN (?)
    `;

    db.query(query, [nome_setor, nomes_celulas, nomes_turnos, ids_indicadores, meses, anos], (err, result) => {
        if (err) return res.status(500).json({ error: err.message });
        res.json({ 
            message: 'Limpeza realizada com sucesso!', 
            registros_removidos: result.affectedRows 
        });
    });
});

// 4. ROTA DELETE (Individual)
app.delete('/api/melhoria_performance/porcentagens/:id', authenticateToken, (req, res) => {
    const { id } = req.params;
    db.query('DELETE FROM melhoria_performance_porcentagens WHERE id = ?', [id], (err) => {
        if (err) return res.status(500).json({ error: 'Erro ao deletar.' });
        res.json({ message: 'Removido com sucesso!' });
    });
});



// =================================================================
// 4. ROTA GET RESULTADOS (REALIZADO) - CORRIGIDA (Mês Opcional)
// =================================================================
app.get('/api/melhoria_performance/resultados', authenticateToken, (req, res) => {
    const { mes, ano } = req.query;

    console.log(`[GET RESULTADOS] Recebido: Ano=${ano}, Mês=${mes}`);

    if (!ano) {
        return res.status(400).json({ error: 'O parâmetro Ano é obrigatório.' });
    }

    let query = `
        SELECT r.*, i.nome_indicador 
        FROM melhoria_performance_resultados r
        JOIN melhoria_performance_indicadores i ON r.id_indicador = i.id
        WHERE r.ano = ?`;

    const params = [ano];

    // SÓ aplica o filtro de mês se ele for enviado
    if (mes && mes !== 'null' && mes !== 'undefined' && mes !== '') {
        console.log(`[GET RESULTADOS] Filtrando pelo mês: ${mes}`);
        query += ` AND r.mes = ?`;
        params.push(mes);
    } else {
        console.log(`[GET RESULTADOS] Trazendo o ano todo de ${ano}`);
    }

    db.query(query, params, (err, results) => {
        if (err) {
            console.error('[GET RESULTADOS] Erro SQL:', err);
            return res.status(500).json({ error: err.message });
        }
        console.log(`[GET RESULTADOS] Sucesso: ${results.length} registros encontrados.`);
        res.json(results);
    });
});
// POST: Salvar ou Editar Resultados (Lançamento em Lote)
app.post('/api/melhoria_performance/resultados', authenticateToken, (req, res) => {
    const { resultados } = req.body;

    if (!resultados || !Array.isArray(resultados) || resultados.length === 0) {
        return res.status(400).json({ error: 'Nenhum dado enviado para salvamento.' });
    }

    // A query utiliza ON DUPLICATE KEY UPDATE para permitir a edição automática
    const query = `
        INSERT INTO melhoria_performance_resultados 
        (nome_setor, nome_celula, nome_turno, id_indicador, valor_realizado, mes, ano)
        VALUES ?
        ON DUPLICATE KEY UPDATE 
        valor_realizado = VALUES(valor_realizado),
        atualizado_em = CURRENT_TIMESTAMP`;

    // Mapeia o payload vindo do Flutter para o formato aceito pelo MySQL ([[]])
    const values = resultados.map(r => [
        r.nome_setor,
        r.nome_celula,
        r.nome_turno,
        r.id_indicador,
        r.valor_realizado,
        r.mes,
        r.ano
    ]);

    db.query(query, [values], (err, results) => {
        if (err) {
            console.error("Erro ao salvar resultados:", err);
            return res.status(500).json({ error: err.message });
        }
        res.status(201).json({
            message: 'Resultados processados com sucesso!',
            affectedRows: results.affectedRows
        });
    });
});

// Rota de indicadores (GET)
app.get('/api/melhoria_performance/indicadores', authenticateToken, (req, res) => {
    // Busca todos os campos, incluindo as novas colunas de configuração
    const query = 'SELECT * FROM melhoria_performance_indicadores WHERE ativo = 1 ORDER BY nome_indicador ASC';

    db.query(query, (err, results) => {
        if (err) return res.status(500).json({ error: err.message });
        res.json(results);
    });
});

// Criar Indicador (POST)
app.post('/api/melhoria_performance/indicadores', authenticateToken, async (req, res) => {
    const {
        nome_indicador,
        is_pct,      // Nova coluna: 1 = %, 0 = Numérico
        is_inverse,  // Nova coluna: 1 = Inverso (Menor é melhor), 0 = Direto
        nome_responsavel,
        email_responsavel,
        email_gerente
    } = req.body;

    try {
        const query = `
            INSERT INTO melhoria_performance_indicadores 
            (nome_indicador, is_pct, is_inverse, nome_responsavel, email_responsavel, email_gerente) 
            VALUES (?, ?, ?, ?, ?, ?)
        `;

        // Garante que os valores booleanos sejam convertidos para 0 ou 1
        const isPctValue = is_pct ? 1 : 0;
        const isInverseValue = is_inverse ? 1 : 0;

        const [result] = await db.promise().execute(query, [
            nome_indicador,
            isPctValue,
            isInverseValue,
            nome_responsavel,
            email_responsavel,
            email_gerente
        ]);

        res.status(201).json({ id: result.insertId, message: "Indicador criado com sucesso" });
    } catch (err) {
        // TRATAMENTO DE DUPLICIDADE (ER_DUP_ENTRY)
        if (err.code === 'ER_DUP_ENTRY') {
            return res.status(409).json({ error: 'Este nome de indicador já existe no sistema.' });
        }
        console.error("Erro SQL POST Indicadores:", err);
        res.status(500).json({ error: 'Erro ao salvar no banco.', details: err.message });
    }
});

// Rota de Atualização (PUT)
app.put('/api/melhoria_performance/indicadores/:id', authenticateToken, async (req, res) => {
    const { id } = req.params;
    const {
        nome_indicador,
        is_pct,
        is_inverse,
        nome_responsavel,
        email_responsavel,
        email_gerente
    } = req.body;

    try {
        const query = `
            UPDATE melhoria_performance_indicadores 
            SET nome_indicador = ?, is_pct = ?, is_inverse = ?, 
                nome_responsavel = ?, email_responsavel = ?, email_gerente = ?
            WHERE id = ?
        `;

        const isPctValue = is_pct ? 1 : 0;
        const isInverseValue = is_inverse ? 1 : 0;

        await db.promise().execute(query, [
            nome_indicador, 
            isPctValue, 
            isInverseValue,
            nome_responsavel, 
            email_responsavel, 
            email_gerente, 
            id
        ]);

        res.json({ message: "Indicador atualizado com sucesso" });
    } catch (err) {
        if (err.code === 'ER_DUP_ENTRY') {
            return res.status(409).json({ error: 'Já existe outro indicador com este nome.' });
        }
        console.error("Erro SQL PUT Indicadores:", err);
        res.status(500).json({ error: 'Erro ao atualizar no banco.' });
    }
});

// Deletar Indicador (DELETE) - Permanece igual
app.delete('/api/melhoria_performance/indicadores/:id', authenticateToken, (req, res) => {
    const { id } = req.params;
    db.query('DELETE FROM melhoria_performance_indicadores WHERE id = ?', [id], (err, result) => {
        if (err) return res.status(500).json({ error: 'Erro ao deletar.' });
        res.json({ message: 'Removido com sucesso!' });
    });
});

app.get('/api/melhoria_performance/setores_vinculados', authenticateToken, (req, res) => {
    const query = 'SELECT DISTINCT nome_setor FROM melhoria_performance_setores ORDER BY nome_setor ASC';
    db.query(query, (err, results) => {
        if (err) return res.status(500).json({ error: err.message });
        res.json(results);
    });
});

app.get('/api/melhoria_performance/gerentes_vinculados', authenticateToken, (req, res) => {
    const query = 'SELECT DISTINCT nome_gerente FROM melhoria_performance_cadastro WHERE nome_gerente IS NOT NULL ORDER BY nome_gerente ASC';
    db.query(query, (err, results) => {
        if (err) return res.status(500).json({ error: err.message });
        res.json(results);
    });
});

app.get('/api/melhoria_performance/celulas_vinculadas', authenticateToken, (req, res) => {
    const query = 'SELECT DISTINCT cel.nome_celula FROM melhoria_performance_celulas cel ORDER BY cel.nome_celula ASC';
    db.query(query, (err, results) => {
        if (err) return res.status(500).json({ error: err.message });
        res.json(results);
    });
});

// --- ROTA DO DASHBOARD ANUAL / RANKING ---

// Rota do Dashboard Anual / Ranking (Atualizada com Porcentagens e Prédio)
// Rota do Dashboard Anual / Ranking (CORRIGIDA COM GROUP BY)
app.get('/api/melhoria_performance/dashboard_anual', authenticateToken, (req, res) => {
    const { ano, setor, gerente, celula, predio, coordenador, lider, turno } = req.query;

    if (!ano) {
        return res.status(400).json({ error: 'O parâmetro ano é obrigatório.' });
    }

    let query = `
        SELECT 
            meses.mes,
            c.id AS id_celula,
            c.nome_celula,
            mc.nome_turno,
            s.nome_setor,
            mc.nome_predio,
            mc.nome_gerente,
            mc.nome_coordenador AS nome_coord,
            mc.nome_lider,
            i.id AS id_indicador,
            i.nome_indicador,
            
            -- O segredo está aqui: MAX() pega apenas um valor, eliminando duplicações de Joins
            MAX(pes.valor_peso) AS valor_peso,
            MAX(m.valor_meta) AS valor_meta,
            MAX(pre.valor_realizado) AS valor_realizado,
            MAX(por.valor_porcentagem) AS valor_porcentagem,
            
            i.limite_min
        FROM (
            SELECT 1 AS mes UNION SELECT 2 UNION SELECT 3 UNION SELECT 4 
            UNION SELECT 5 UNION SELECT 6 UNION SELECT 7 UNION SELECT 8 
            UNION SELECT 9 UNION SELECT 10 UNION SELECT 11 UNION SELECT 12
        ) AS meses
        CROSS JOIN melhoria_performance_celulas c
        JOIN melhoria_performance_indicadores i
        JOIN melhoria_performance_cadastro mc ON mc.id_celula = c.id
        JOIN melhoria_performance_setores s ON s.id = mc.id_setor
        LEFT JOIN melhoria_performance_pesos pes 
            ON pes.id_indicador = i.id 
            AND pes.nome_celula = c.nome_celula COLLATE utf8mb4_unicode_ci
            AND pes.nome_turno = mc.nome_turno COLLATE utf8mb4_unicode_ci
            AND pes.mes = meses.mes
            AND pes.ano = ?
        LEFT JOIN melhoria_performance_metas m 
            ON m.id_indicador = i.id 
            AND m.nome_celula = c.nome_celula COLLATE utf8mb4_unicode_ci
            AND m.nome_turno = mc.nome_turno COLLATE utf8mb4_unicode_ci
            AND m.mes = meses.mes
            AND m.ano = ?
        LEFT JOIN melhoria_performance_resultados pre 
            ON pre.id_indicador = i.id 
            AND pre.nome_celula = c.nome_celula COLLATE utf8mb4_unicode_ci
            AND pre.nome_turno = mc.nome_turno COLLATE utf8mb4_unicode_ci
            AND pre.mes = meses.mes 
            AND pre.ano = ?
        LEFT JOIN melhoria_performance_porcentagens por
            ON por.id_indicador = i.id
            AND por.nome_celula = c.nome_celula COLLATE utf8mb4_unicode_ci
            AND por.nome_turno = mc.nome_turno COLLATE utf8mb4_unicode_ci
            AND por.mes = meses.mes
            AND por.ano = ?
        WHERE 1=1
    `;

    const params = [ano, ano, ano, ano];

    // Filtros dinâmicos
    if (setor && setor !== 'Todos') {
        query += ` AND s.nome_setor = ?`;
        params.push(setor);
    }
    if (predio && predio !== 'Todos') {
        query += ` AND mc.nome_predio = ?`;
        params.push(predio);
    }
    if (gerente && gerente !== 'Todos') {
        query += ` AND mc.nome_gerente = ?`;
        params.push(gerente);
    }
    if (celula && celula !== 'Todos') {
        query += ` AND c.nome_celula = ?`;
        params.push(celula);
    }
    if (coordenador && coordenador !== 'Todos') {
        query += ` AND mc.nome_coordenador = ?`;
        params.push(coordenador);
    }
    if (lider && lider !== 'Todos') {
        query += ` AND mc.nome_lider = ?`;
        params.push(lider);
    }
    if (turno && turno !== 'Todos') {
        query += ` AND mc.nome_turno = ?`;
        params.push(turno);
    }

    // O GROUP BY garante que cada indicador só apareça UMA vez por célula/mês
    query += ` 
        GROUP BY 
            meses.mes, c.id, c.nome_celula, mc.nome_turno, s.nome_setor, 
            mc.nome_predio, mc.nome_gerente, mc.nome_coordenador, 
            mc.nome_lider, i.id, i.nome_indicador, i.limite_min
    `;

    db.query(query, params, (err, results) => {
        if (err) {
            console.error('Erro ao buscar dashboard anual:', err);
            return res.status(500).json({ error: 'Erro interno no servidor' });
        }
        res.json(results);
    });
});
app.get('/api/melhoria_performance/historico_anual_celula', authenticateToken, (req, res) => {
    const { ano, nome_celula, nome_turno, tipo_filtro, valor_filtro } = req.query;
    // Filtros de Contexto
    const { setor, predio, gerente, coordenador, lider, turno, celula } = req.query;

    if (!ano) return res.status(400).json({ error: 'Ano obrigatório.' });

    let wherePrincipal = '';
    let params = [];
    const tipo = tipo_filtro ? tipo_filtro.toString().toLowerCase() : '';

    // 1. Configuração do Filtro Principal
    if (tipo && valor_filtro) {
        params.push(valor_filtro);
        switch (tipo) {
            case 'setor': wherePrincipal = 's.nome_setor = ?'; break;
            case 'prédio': 
            case 'predio': wherePrincipal = 'mc.nome_predio = ?'; break;
            case 'gerente': wherePrincipal = 'mc.nome_gerente = ?'; break;
            case 'coordenador': wherePrincipal = 'mc.nome_coordenador = ?'; break;
            case 'líder': 
            case 'lider': wherePrincipal = 'mc.nome_lider = ?'; break;
            case 'célula': 
            case 'celula': wherePrincipal = 'c.nome_celula = ?'; break;
            default: wherePrincipal = 's.nome_setor = ?'; 
        }
    } else if (req.query.nome_celula) {
        wherePrincipal = 'c.nome_celula = ?';
        params.push(req.query.nome_celula);
    } else {
        wherePrincipal = '1=1'; 
    }

    // 2. Filtros de Contexto
    let whereContexto = '';
    const addFilter = (col, val, tipoOrigem) => {
        if (val && val !== 'Todos' && val !== 'null' && tipo !== tipoOrigem) {
            whereContexto += ` AND ${col} = ?`;
            params.push(val);
        }
    };

    addFilter('s.nome_setor', setor, 'setor');
    addFilter('mc.nome_predio', predio, 'predio');
    addFilter('mc.nome_gerente', gerente, 'gerente');
    addFilter('mc.nome_coordenador', coordenador, 'coordenador');
    addFilter('mc.nome_lider', lider, 'lider');
    
    if (turno && turno !== 'Todos') {
        whereContexto += ` AND mc.nome_turno = ?`;
        params.push(turno);
    }
    
    if (celula && celula !== 'Todos' && tipo !== 'celula') {
        whereContexto += ` AND c.nome_celula = ?`;
        params.push(celula);
    }

    if (!tipo && nome_celula && nome_turno && nome_turno !== 'Consolidado') {
        whereContexto += ` AND mc.nome_turno = ?`;
        params.push(nome_turno);
    }

    const whereParams = [...params];
    const finalParams = [...whereParams, ano, ano, ano, ano];

    // SQL OTIMIZADO COM GROUP BY
    // Isso garante que Absenteísmo venha com peso 10 (uma vez) e Eficiência com peso 15 (uma vez)
    const query = `
        SELECT 
            meses.mes,
            i.nome_indicador,
            
            -- MAX() seleciona o valor único correto, eliminando duplicatas de join
            MAX(res.valor_realizado) AS valor_real,
            MAX(m.valor_meta) AS meta,
            MAX(p.valor_peso) AS peso,
            MAX(por.valor_porcentagem) AS porcentagem,
            
            MAX(valid_cells.nome_celula) as nome_celula,
            MAX(valid_cells.nome_turno) as nome_turno

        FROM (
            SELECT 1 AS mes UNION SELECT 2 UNION SELECT 3 UNION SELECT 4 
            UNION SELECT 5 UNION SELECT 6 UNION SELECT 7 UNION SELECT 8 
            UNION SELECT 9 UNION SELECT 10 UNION SELECT 11 UNION SELECT 12
        ) AS meses
        CROSS JOIN melhoria_performance_indicadores i
        CROSS JOIN (
            SELECT DISTINCT c.nome_celula, mc.nome_turno
            FROM melhoria_performance_cadastro mc
            JOIN melhoria_performance_celulas c ON c.id = mc.id_celula
            JOIN melhoria_performance_setores s ON s.id = mc.id_setor
            WHERE ${wherePrincipal} ${whereContexto}
        ) AS valid_cells
        
        LEFT JOIN melhoria_performance_resultados res 
            ON res.id_indicador = i.id 
            AND res.mes = meses.mes 
            AND res.ano = ? 
            AND res.nome_celula COLLATE utf8mb4_unicode_ci = valid_cells.nome_celula COLLATE utf8mb4_unicode_ci
            AND res.nome_turno COLLATE utf8mb4_unicode_ci = valid_cells.nome_turno COLLATE utf8mb4_unicode_ci
        LEFT JOIN melhoria_performance_metas m
            ON m.id_indicador = i.id 
            AND m.mes = meses.mes 
            AND m.ano = ?
            AND m.nome_celula COLLATE utf8mb4_unicode_ci = valid_cells.nome_celula COLLATE utf8mb4_unicode_ci
            AND m.nome_turno COLLATE utf8mb4_unicode_ci = valid_cells.nome_turno COLLATE utf8mb4_unicode_ci
        LEFT JOIN melhoria_performance_pesos p
            ON p.id_indicador = i.id 
            AND p.mes = meses.mes 
            AND p.ano = ?
            AND p.nome_celula COLLATE utf8mb4_unicode_ci = valid_cells.nome_celula COLLATE utf8mb4_unicode_ci
            AND p.nome_turno COLLATE utf8mb4_unicode_ci = valid_cells.nome_turno COLLATE utf8mb4_unicode_ci
        LEFT JOIN melhoria_performance_porcentagens por
            ON por.id_indicador = i.id 
            AND por.mes = meses.mes 
            AND por.ano = ?
            AND por.nome_celula COLLATE utf8mb4_unicode_ci = valid_cells.nome_celula COLLATE utf8mb4_unicode_ci
            AND por.nome_turno COLLATE utf8mb4_unicode_ci = valid_cells.nome_turno COLLATE utf8mb4_unicode_ci
        
        -- Agrupamento obrigatório para evitar duplicidade visual (Ex: 20.0 em Absenteísmo)
        GROUP BY meses.mes, i.nome_indicador
        
        ORDER BY i.nome_indicador ASC, meses.mes ASC
    `;

    db.query(query, finalParams, (err, results) => {
        if (err) {
            console.error("ERRO SQL:", err);
            return res.status(500).json({ error: err.message });
        }
        res.json(results);
    });
});
// Rota para excluir todos os resultados de uma célula específica em um mês/ano
app.delete('/api/melhoria_performance/resultados_celula', authenticateToken, (req, res) => {
    const { nome_celula, nome_turno, mes, ano } = req.query;

    if (!nome_celula || !nome_turno || !mes || !ano) {
        return res.status(400).json({ error: 'Parâmetros insuficientes para exclusão.' });
    }

    const query = `
        DELETE FROM melhoria_performance_resultados 
        WHERE nome_celula = ? AND nome_turno = ? AND mes = ? AND ano = ?`;

    db.query(query, [nome_celula, nome_turno, mes, ano], (err, result) => {
        if (err) return res.status(500).json({ error: err.message });
        res.json({ message: 'Dados da célula removidos!', affectedRows: result.affectedRows });
    });
});


// Rota para verificar a última versão disponível
app.get('/api/check-update', (req, res) => {
    const query = 'SELECT version_code, version_name, apk_url FROM app_versions ORDER BY created_at DESC LIMIT 1';
    db.query(query, (err, results) => {
        if (err || results.length === 0) {
            return res.status(500).json({ error: 'Erro ao buscar versão' });
        }
        res.json(results[0]);
    });
});
// Localize onde você define as pastas estáticas no server.js
app.use('/assets', express.static(path.join(__dirname, 'assets'), {
    setHeaders: (res, path) => {
        // Isso permite que o player de áudio busque partes do arquivo (buffer)
        res.setHeader('Accept-Ranges', 'bytes');
    }
}));