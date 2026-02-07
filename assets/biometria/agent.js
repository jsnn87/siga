const express = require('express');
const { execFile, exec } = require('child_process');
const path = require('path');
const cors = require('cors');
const fs = require('fs');

const app = express();
app.use(cors());
app.use(express.json());

// === CONFIGURAÇÃO DE CAMINHOS ABSOLUTOS ===
// Garante que o Node sempre olhe para a pasta correta, independente de onde foi iniciado
const SCANNER_DIR = 'C:\\projeto\\siga\\assets\\biometria';
const SCANNER_EXE = 'C:\\projeto\\siga\\assets\\biometria\\enrol.exe';

console.log("=== AGENTE DE BIOMETRIA (V13 - COM RESET DE LUZ) ===");
console.log("Diretório de Trabalho:", SCANNER_DIR);
console.log("Executável Alvo:", SCANNER_EXE);

// Variável para armazenar o processo de captura em andamento
let activeScanProcess = null;

// --- FUNÇÕES AUXILIARES ---

// 1. Mata o processo pelo PID (Windows Force Kill)
const killProcess = (pid) => {
    return new Promise((resolve) => {
        if (!pid) { 
            resolve(); 
            return; 
        }
        console.log(`--> Matando processo PID: ${pid}...`);
        // /F = Força bruta, /T = Mata a árvore de processos filhos (importante para drivers)
        exec(`taskkill /pid ${pid} /T /F`, (err, stdout, stderr) => {
            if (err) {
                // Ignora erro se o processo já tiver fechado sozinho
                // console.log("Aviso no Taskkill (pode já estar fechado):", err.message);
            } else {
                console.log("--> Processo encerrado com sucesso.");
            }
            resolve();
        });
    });
};

// 2. Executa o comando RESET para apagar a luz do leitor
const resetHardware = () => {
    return new Promise((resolve) => {
        console.log("--> Enviando comando 'reset' para apagar a luz...");
        
        // Executa: enrol.exe reset
        // Isso faz UFS_Init() seguido de UFS_Uninit()
        execFile(SCANNER_EXE, ['reset'], { cwd: SCANNER_DIR }, (error, stdout, stderr) => {
            if (error) {
                console.error("Erro ao resetar hardware:", error.message);
            } else {
                console.log("--> Hardware resetado (Luz deve apagar).");
            }
            resolve();
        });
    });
};

// --- ROTAS ---

// Rota de Captura
app.get('/capturar', async (req, res) => {
    console.log("--> Recebida solicitação de captura...");

    if (!fs.existsSync(SCANNER_EXE)) {
        console.error(`ERRO CRÍTICO: Arquivo não encontrado em: ${SCANNER_EXE}`);
        return res.status(500).json({ error: 'Binário enrol.exe não encontrado.' });
    }

    // Se já existe um processo rodando, limpa tudo antes de começar o novo
    if (activeScanProcess) {
        console.log("--> Limpando captura anterior pendente...");
        await killProcess(activeScanProcess.pid);
        await resetHardware();
        activeScanProcess = null;
    }

    // Inicia o enrol.exe no modo CAPTURE
    const child = execFile(SCANNER_EXE, ['capture'], { cwd: SCANNER_DIR }, (error, stdout, stderr) => {
        // Se este era o processo ativo, limpa a referência
        if (activeScanProcess === child) {
            activeScanProcess = null;
        }

        if (error) {
            // Verifica se foi morto intencionalmente (Cancelamento)
            // Código 1 ou killed=true indicam que foi interrompido
            if (error.killed || error.signal === 'SIGTERM' || error.code === 1) {
                console.log("--> Captura interrompida/cancelada (Log esperado).");
                return res.status(499).json({ error: 'Captura cancelada.' });
            }

            console.error("Erro EXE:", error.message);
            // Pega a mensagem real do console do C++
            const msg = stdout.trim() || error.message; 
            return res.status(500).json({ error: `Erro de hardware: ${msg}` });
        }

        // Processamento do Sucesso (Parse do Template HEX)
        const output = stdout.toString();
        const lines = output.split(/\r?\n/);
        let bestTemplate = "";

        // Procura a linha com o HEXADECIMAL
        for (const line of lines) {
            const cleanLine = line.trim();
            // Verifica se tem apenas caracteres Hexadecimais e tamanho suficiente (>300)
            if (cleanLine.length > 300 && /^[0-9A-Fa-f]+$/.test(cleanLine)) {
                if (cleanLine.length > bestTemplate.length) {
                    bestTemplate = cleanLine;
                }
            }
        }

        if (!bestTemplate) {
            console.error("Falha: Nenhum template limpo encontrado na saída.");
            return res.status(500).json({ error: 'Leitura ruim. Tente novamente.' });
        }

        bestTemplate = bestTemplate.toUpperCase();
        console.log(`--> Sucesso! Template capturado (${bestTemplate.length} chars).`);
        res.json({ template: bestTemplate });
    });

    // Guarda a referência do processo para poder cancelar depois
    activeScanProcess = child;
});

// Rota de Cancelamento
app.get('/cancelar', async (req, res) => {
    console.log("--> Recebida solicitação de CANCELAMENTO.");
    
    if (activeScanProcess) {
        const pid = activeScanProcess.pid;
        
        // 1. Mata o processo que está travando o USB (Luz fica acesa aqui)
        await killProcess(pid);
        activeScanProcess = null;

        // 2. Roda o comando RESET para forçar a luz a apagar
        // Espera um pouquinho para o Windows liberar o handle do USB
        setTimeout(async () => {
            await resetHardware();
        }, 200);
        
        return res.json({ message: 'Scanner cancelado e luz apagada.' });
    } else {
        // Mesmo sem processo ativo na variável, roda o reset por segurança
        // caso tenha ficado algum processo "zumbi" ou a luz esteja presa
        console.log("--> Nenhum processo ativo, forçando reset preventivo.");
        await resetHardware();
        return res.json({ message: 'Scanner resetado.' });
    }
});

const PORT = 8888;
app.listen(PORT, () => {
    console.log(`Agente rodando na porta ${PORT}`);
    console.log(`Aguardando requisições em http://localhost:${PORT}/capturar`);
});