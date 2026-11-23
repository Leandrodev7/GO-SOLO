# GO SOLO 1.0 · referência estável

Esta pasta guarda os arquivos da primeira versão aprovada na revisão final.

## Como abrir

Dentro desta pasta, execute:

```
python -m http.server 8000 --bind 127.0.0.1
```

Depois acesse `http://localhost:8000`.

## O que esta versão faz

- Lê CSV e XLSX no navegador.
- Aponta duplicidades prováveis, linhas repetidas, campos vazios, formatos inválidos e diferenças entre duas versões.
- Mostra problema, localização, motivo, prova e recomendação para cada achado.
- Permite marcar cada achado como Pendente, Resolvido ou Ignorado.
- Não altera, salva nem envia o arquivo.

## Limites conhecidos

Os testes cobriram os cenários experimentados. Eles não provam que a ferramenta está livre de erro em qualquer tipo de planilha.

- A comparação usa uma coluna-chave escolhida, com padrão na primeira coluna.
- Chaves vazias ou repetidas são sinalizadas antes da comparação.
- Um telefone vazio aparece como Campo vazio, gravidade Baixa.
- A leitura depende dos arquivos locais em `vendor/`.

## Regra de preservação

Não alterar o motor de auditoria sem novo ciclo de backup e teste. Para qualquer mudança, copie esta pasta antes de mexer nos arquivos.

## Bibliotecas de terceiros

Os avisos de licença da Papa Parse e da SheetJS Community Edition estão em `vendor/LICENCAS.md`, com os textos completos das licenças e a atribuição exigida.

## Conferência

Os hashes dos arquivos desta referência estão em `CHECKSUMS.txt`.
