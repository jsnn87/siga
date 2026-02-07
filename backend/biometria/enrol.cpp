#include <stdio.h>
#include <string.h>
#include <stdlib.h>
#include <time.h>

// Inclui o header do Scanner que você enviou
#include "UFScanner.h"

// --- DECLARAÇÃO MANUAL DAS FUNÇÕES DO MATCHER (Já que UFMatcher.h não foi enviado) ---
// Essas funções estão dentro da UFMatcher.dll e permitem a comparação inteligente
extern "C" {
    // Cria uma instância do comparador
    int UFM_Create(void** hMatcher);
    // Destrói a instância
    int UFM_Delete(void* hMatcher);
    // Compara dois templates (1:1)
    int UFM_Verify(void* hMatcher, unsigned char* pTemplate1, int nTemplate1Size, 
                   unsigned char* pTemplate2, int nTemplate2Size, int* pnVerifyResult);
    // Configura parâmetros (ex: nível de segurança)
    int UFM_SetParameter(void* hMatcher, int nParamId, int nValue);
}

// Função auxiliar: Converte String Hex para Array de Bytes
int hexStringToBytes(const char* hex, unsigned char* buffer, int bufferSize) {
    int len = strlen(hex);
    if (len % 2 != 0 || len / 2 > bufferSize) return 0;
    
    for (int i = 0; i < len; i += 2) {
        unsigned int byte;
        sscanf(&hex[i], "%02x", &byte);
        buffer[i / 2] = (unsigned char)byte;
    }
    return len / 2;
}

// Função auxiliar: Converte Array de Bytes para String Hex
void bytesToHexString(unsigned char* data, int len) {
    for (int i = 0; i < len; i++) {
        printf("%02x", data[i]);
    }
    printf("\n");
}

// --- COMANDO: CAPTURAR ---
int do_capture(void* hScanner) {
    int result;
    
    // Tenta capturar a imagem (aguarda dedo)
    // Nota: Pode-se adicionar um loop com timeout aqui se necessário
    result = UFS_CaptureSingleImage(hScanner);
    
    if (result != UFS_OK) {
        printf("Erro: Falha na captura (Codigo %d)\n", result);
        return 1;
    }

    // Extrai o template da imagem capturada
    unsigned char templateData[1024];
    int templateSize = 1024;
    int enrollQuality = 0;

    result = UFS_ExtractEx(hScanner, 1024, templateData, &templateSize, &enrollQuality);

    if (result == UFS_OK) {
        // SUCESSO: Imprime o template em HEX para o Flutter ler
        bytesToHexString(templateData, templateSize);
        return 0;
    } else {
        printf("Erro: Falha ao extrair template (Codigo %d)\n", result);
        return 1;
    }
}

// --- COMANDO: VERIFICAR (MATCH) ---
int do_verify(char* hexTemplate1, char* hexTemplate2) {
    void* hMatcher = NULL;
    int result = UFM_Create(&hMatcher);
    
    if (result != UFS_OK || hMatcher == NULL) {
        printf("Erro: Falha ao iniciar Matcher (Codigo %d)\n", result);
        return 1;
    }

    // Define nível de segurança (padrão normal)
    // 302 = Segurança; 4 = Normal (Consultar doc Suprema para valores exatos)
    // UFM_SetParameter(hMatcher, 302, 4); 

    unsigned char t1[1024];
    unsigned char t2[1024];
    
    int size1 = hexStringToBytes(hexTemplate1, t1, 1024);
    int size2 = hexStringToBytes(hexTemplate2, t2, 1024);

    if (size1 == 0 || size2 == 0) {
        printf("Erro: Templates invalidos\n");
        UFM_Delete(hMatcher);
        return 1;
    }

    int matchResult = 0;
    // Realiza a comparação matemática
    result = UFM_Verify(hMatcher, t1, size1, t2, size2, &matchResult);

    UFM_Delete(hMatcher);

    if (result == UFS_OK) {
        if (matchResult == 1) {
            printf("MATCH\n"); // São a mesma pessoa
            return 0;
        } else {
            printf("NO_MATCH\n"); // Pessoas diferentes
            return 0;
        }
    } else {
        printf("Erro: Falha na comparacao (Codigo %d)\n", result);
        return 1;
    }
}

// --- MAIN ---
int main(int argc, char* argv[]) {
    if (argc < 2) {
        printf("Uso: scanner_cli <comando> [args...]\n");
        printf("Comandos:\n  capture\n  verify <template1> <template2>\n");
        return 1;
    }

    // Se for comando de VERIFY, não precisa iniciar o Scanner (Hardware), só o Matcher (Software)
    if (strcmp(argv[1], "verify") == 0) {
        if (argc < 4) {
            printf("Erro: verify precisa de 2 templates\n");
            return 1;
        }
        return do_verify(argv[2], argv[3]);
    }

    // Se for CAPTURE, precisa iniciar o Scanner
    if (strcmp(argv[1], "capture") == 0) {
        int result = UFS_Init();
        if (result != UFS_OK) {
            printf("Erro: Falha ao iniciar SDK Scanner (Codigo %d)\n", result);
            return 1;
        }

        void* hScanner = NULL;
        result = UFS_GetScannerHandle(0, &hScanner); // Pega o primeiro scanner USB

        if (result != UFS_OK || hScanner == NULL) {
            printf("Erro: Nenhum scanner conectado.\n");
            UFS_Uninit();
            return 1;
        }

        int ret = do_capture(hScanner);

        UFS_Uninit();
        return ret;
    }

    printf("Erro: Comando desconhecido\n");
    return 1;
}