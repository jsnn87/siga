#include <stdio.h>
#include <string.h>
#include <stdlib.h>
#include <ctype.h>

// Detecta sistema para usar o sleep correto
#ifdef _WIN32
    #include <windows.h>
    #define SLEEP(ms) Sleep(ms)
#else
    #include <unistd.h>
    #define SLEEP(ms) usleep(ms * 1000)
#endif

extern "C" {
    #include "UFScanner.h"
    #include "UFMatcher.h"
}

#ifndef UFS_OK
#define UFS_OK 0
#endif
#ifndef UFM_OK
#define UFM_OK 0
#endif

// --- Funções Auxiliares ---

// Converte Binário para Hex e imprime no STDOUT
void printBytesToHex(unsigned char* data, int len) {
    for (int i = 0; i < len; i++) {
        fprintf(stdout, "%02X", data[i]);
    }
    fflush(stdout);
}

// NOVA FUNÇÃO INTELIGENTE: Remove espaços, enters e valida
int hexStringToBytes(const char* rawHex, unsigned char* buffer, int maxBufferLen) {
    char cleanHex[4096]; // Buffer temporário para limpar a string
    int cleanLen = 0;

    // 1. Limpeza da String (Remove espaços e valida caracteres)
    for (int i = 0; rawHex[i] != '\0'; i++) {
        char c = rawHex[i];
        
        // Ignora espaços em branco, tabs e novas linhas
        if (isspace(c)) continue; 

        // Verifica se é um caractere Hex válido (0-9, A-F, a-f)
        if (isxdigit(c)) {
            if (cleanLen < 4095) {
                cleanHex[cleanLen++] = c;
            }
        } else {
            // Se achar algo estranho, avisa
            fprintf(stderr, ">> Erro: Caractere invalido encontrado na posicao %d: '%c'\n", i, c);
            return 0;
        }
    }
    cleanHex[cleanLen] = '\0';

    // 2. Validação de Tamanho
    if (cleanLen == 0) {
        fprintf(stderr, ">> Erro: String vazia.\n");
        return 0;
    }
    if (cleanLen % 2 != 0) {
        fprintf(stderr, ">> Erro: Tamanho da string Hex e impar (%d).\n", cleanLen);
        return 0;
    }

    // 3. Conversão
    int finalLen = cleanLen / 2;
    if (finalLen > maxBufferLen) {
        fprintf(stderr, ">> Erro: Template muito grande para o buffer (%d bytes).\n", finalLen);
        return 0;
    }

    for (int i = 0; i < finalLen; i++) {
        unsigned int byteVal;
        sscanf(&cleanHex[i * 2], "%02X", &byteVal);
        buffer[i] = (unsigned char)byteVal;
    }
    
    return finalLen;
}

// --- Função de Captura ---
int captureAndExtractTemplate(void* hScanner, unsigned char* templateData, int* templateSize) {
    int result;
    int enrollQuality = 0;

    fprintf(stderr, ">> Coloque o dedo no leitor...\n");

    // Loop de captura até conseguir ou ser cancelado
    while ((result = UFS_CaptureSingleImage(hScanner)) != UFS_OK) {
        SLEEP(100); // Espera 100ms antes de tentar de novo para não travar a CPU
    }

    fprintf(stderr, ">> Capturado. Extraindo...\n");

    result = UFS_ExtractEx(hScanner, 1024, templateData, templateSize, &enrollQuality);

    if (result == UFS_OK) {
        return UFS_OK;
    } else {
        fprintf(stderr, ">> Falha ao extrair. Erro: %d\n", result);
        return result;
    }
}

// --- MAIN ---
int main(int argc, char* argv[]) {
    if (argc < 2) {
        fprintf(stderr, "Uso: ./enrol.exe capture  OU  ./enrol.exe [HEX_STRING]  OU  ./enrol.exe reset\n");
        return 1;
    }

    // === COMANDO DE RESET (APAGA A LUZ) ===
    // Este comando deve ser chamado pelo Agent.js quando houver cancelamento
    if (strcmp(argv[1], "reset") == 0) {
        UFS_Init();   // Conecta ao driver
        UFS_Uninit(); // Desconecta e APAGA A LUZ
        return 0;
    }

    int result;
    void* hScanner = NULL;
    void* hMatcher = NULL;

    // Inicializa Scanner para operações normais
    if (strcmp(argv[1], "capture") == 0) {
        if (UFS_Init() != UFS_OK) {
            fprintf(stderr, "Falha no UFS_Init.\n");
            return 1;
        }

        result = UFS_GetScannerHandle(0, &hScanner);
        if (result != UFS_OK || hScanner == NULL) {
            fprintf(stderr, "Scanner nao encontrado.\n");
            UFS_Uninit();
            return 1;
        }
    }

    // --- MODO 1: CAPTURA ---
    if (strcmp(argv[1], "capture") == 0) {
        unsigned char tpl[1024];
        int size = 0;

        // Configura timeout para não ficar preso eternamente (opcional)
        // UFS_SetParameter(hScanner, 301, 5000); 

        if (captureAndExtractTemplate(hScanner, tpl, &size) == UFS_OK) {
            printBytesToHex(tpl, size);
            UFS_Uninit(); // Sucesso: Apaga a luz
            return 0;
        } else {
            UFS_Uninit(); // Erro: Apaga a luz
            return 1;
        }
    } 
    // --- MODO 2: COMPARAÇÃO (MATCH) ---
    // Se não for capture nem reset, assume que são templates para comparar
    else {
        // Inicializa apenas o Matcher (Software), não precisa do Scanner (Hardware)
        if (UFM_Create(&hMatcher) != UFM_OK) {
            fprintf(stderr, "Falha no UFM_Create.\n");
            return 1;
        }

        // Argumento 1: Template vindo do Leitor
        char* hexInput = argv[1];
        unsigned char template1[1024];
        int size1 = hexStringToBytes(hexInput, template1, 1024);

        if (size1 == 0) {
            UFM_Delete(hMatcher);
            return 1;
        }

        // Argumento 2: Template vindo do Banco
        // Verifica se existe o segundo argumento
        if (argc < 3) {
             fprintf(stderr, "Erro: Precisa de 2 templates para comparar.\n");
             UFM_Delete(hMatcher);
             return 1;
        }

        char* hexDb = argv[2];
        unsigned char template2[1024];
        int size2 = hexStringToBytes(hexDb, template2, 1024);

        if (size2 == 0) {
            UFM_Delete(hMatcher);
            return 1;
        }

        int verifySucceed = 0;
        result = UFM_Verify(hMatcher, template1, size1, template2, size2, &verifySucceed);

        if (result == UFM_OK) {
            if (verifySucceed == 1) {
                fprintf(stdout, "true");
            } else {
                fprintf(stdout, "false");
            }
        } else {
            fprintf(stderr, "Erro no Verify: %d\n", result);
        }

        UFM_Delete(hMatcher);
    }

    return 0;
}