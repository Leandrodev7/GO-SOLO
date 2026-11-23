# GO SOLO — roadmap

Auditoria inteligente de planilhas e arquivos.

Encontra problemas, mostra as evidências e orienta o usuário sobre o que precisa ser conferido.

Regra principal: não altera os arquivos originais, não corrige dados automaticamente e não envia informações para servidores. A leitura acontece no navegador.

## O que o GO SOLO procura

- Dados duplicados.
- Campos vazios.
- E-mails e telefones inválidos.
- Informações diferentes entre duas planilhas.
- Registros adicionados ou excluídos.
- Dados alterados de uma versão para outra.

## O que ele entrega

Para cada achado:

- **Problema:** o que foi encontrado.
- **Localização:** arquivo, linha e coluna.
- **Explicação:** por que aquilo merece atenção.
- **Prova:** os valores reais das linhas envolvidas.
- **Recomendação:** o que o usuário deve conferir.

Um problema por vez, com navegação entre os achados. Cada ocorrência pode ser marcada como **Pendente**, **Resolvido** ou **Ignorado**.

A decisão é do usuário. O GO SOLO aponta, não corrige.

## Ordem de trabalho

| Etapa | Estado | Detalhe |
|---|---|---|
| 1. Confiabilidade | Concluído | Arquivo, linha e coluna em cada alerta; prova gerada dos dados lidos; nenhum exemplo fixo depois da leitura. |
| 2. Auditoria individual | Concluído | Duplicidade provável, linha repetida, campo vazio, e-mail inválido, telefone inválido. |
| 3. Comparação | Concluído | Inclusões, exclusões, alterações e registros iguais; coluna-chave escolhível. |
| 4. Relatório | Concluído | Um achado por vez, com Anterior/Próximo e agrupamento por situação. |
| 5. Revisão | Concluído | Ciclo Pendente → Resolvido → Ignorado → Pendente. |
| 6. Testes | Concluído | CSV e XLSX, 6/30/5.000 linhas, comparação por `id`, `nome` e telefone, chaves vazias e repetidas, colunas em ordens diferentes, estados, prova, privacidade e zero requisições durante a leitura. |
| 7. Acabamento | Pendente | Textos e indicadores das seções inferiores revisados; aparência e preparação para publicação ainda não feitas. |

## Próximos passos

1. Revisar aparência e responsividade sem alterar o comportamento já validado.
2. Preparar a publicação da versão estática.
3. Se surgir nova inconsistência, corrigir uma por vez, com backup e teste.

## Restrições mantidas

- Sem backend, login ou envio de arquivo.
- Sem limpeza automática dos dados.
- Sem exemplos ou métricas inventadas no relatório real.
- Sem alteração do documento original.

## Como testar

```
python -m http.server 8000 --bind 127.0.0.1
```

Depois abrir `http://localhost:8000`, escolher um CSV ou XLSX e, se quiser comparar, escolher o segundo arquivo e a coluna-chave.
