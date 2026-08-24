# Arquitetura do DOC Assistente

## Objetivo

Centralizar tarefas repetitivas de documentacao tecnica em uma aplicacao desktop unica, mantendo cada dominio isolado e permitindo empacotamento portatil no Windows.

## Camadas

### Apresentacao

- `doc_assistente.py`: menu principal e roteamento dos modulos.
- `interface_rrt.py`: lote de formularios, validacao, atividades, historico e ferramentas.
- `nr_interface.py`: configuracao e acompanhamento de certificados.
- `antichamas_interface.py`: formulario e selecao dos documentos de saida.

### Dominio

- `activity_catalog.py`: normalizacao e multiplicidade das atividades.
- `retification.py`: diff e regras de seguranca para retificacao.
- `mezanino_calculator.py`: calculos deterministas isolados da IA.
- `rrt_records.py`: fichas versionadas e rastreabilidade.
- `history_store.py`: persistencia e bloqueio contra duplicidade.

### Integracoes

- `automacao_rrt_cau_definitiva.py`: interacao com o portal via Playwright.
- `descritivo_generator.py` e `memorial_ai_generator.py`: chamadas opcionais de IA.
- `nr_certificados.py`: Excel e templates PDF.
- `antichamas_generator.py`: Word/PDF e assinatura visual.

### Infraestrutura

- `app_runtime.py`: resolve recursos no codigo-fonte e no pacote PyInstaller.
- `openai_key_store.py` e `siccau_password_store.py`: protecao DPAPI por usuario do Windows.
- `backup_state.py`: copia controlada do estado operacional.

## Fluxo RRT

```text
Adicionar Word
    -> converter para dados estruturados
    -> validar campos
    -> vincular atividades
    -> confirmar operacao
    -> worker Playwright
    -> registrar resultado e artefatos
```

Cada formulario possui identificador estavel. Assim, a atividade e o resultado continuam ligados ao cliente correto mesmo quando arquivos de pastas diferentes entram no mesmo lote.

## Decisoes de seguranca

- Nenhuma credencial e incluida no repositorio.
- Resultados incertos bloqueiam repeticao automatica.
- Operacoes reais exigem confirmacao explicita.
- A automacao gera capturas de diagnostico sem fabricar um PDF oficial.
- Recursos privados e documentos reais ficam fora do controle de versao.

## Versao publica

Os binarios, templates empresariais, prompts internos completos e arquivos de clientes foram removidos. Os pontos de configuracao permanecem visiveis para demonstrar a arquitetura sem expor informacoes operacionais.
