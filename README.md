<p align="center">
  <img src="assets/logo_doc.png" alt="Logo DOC Assistente" width="150">
</p>

# DOC Assistente

Aplicacao desktop em Python para centralizar fluxos operacionais de engenharia e arquitetura: automacao de RRT, certificados NR, documentacao anti-chamas e geracao assistida de documentos tecnicos.

Esta e uma **versao publica sanitizada para portfolio**. Credenciais, dados de clientes, formularios reais, boletos, certificados, templates empresariais e navegadores empacotados nao fazem parte do repositorio.

![Menu principal do DOC Assistente](docs/images/menu-principal.png)

## Destaques

- Interface desktop modular desenvolvida com Tkinter.
- Automacao web com Playwright e seletores resilientes.
- Leitura e preenchimento de Word, Excel e PDF.
- Processamento em lote com rastreabilidade por formulario.
- Historico local em SQLite e bloqueio contra operacoes duplicadas.
- Integracao opcional com OpenAI para documentos tecnicos.
- Armazenamento local de segredos protegido pela DPAPI do Windows.
- Empacotamento portatil com PyInstaller e verificacao de integridade.
- Testes de regras puras e auditoria automatica da copia publica.

## Modulos

| Modulo | Responsabilidade |
| --- | --- |
| Automacao RRT | Validacao de formularios, atividades, emissao assistida, consulta, retificacao e organizacao de resultados |
| Automacao NR | Leitura de planilhas e geracao em lote de certificados por curso |
| Anti-chamas | Geracao de atestados, Anexo Q/CMAR e certificados a partir de dados estruturados |
| Documentos tecnicos | Descritivos, calculo de mezanino e memoriais baseados em arquivos fornecidos pelo usuario |

## Tecnologias

- Python 3.11+
- Tkinter
- Playwright
- python-docx
- openpyxl
- PyMuPDF
- SQLite
- Windows DPAPI
- OpenAI API opcional
- PyInstaller no pacote de producao

## Arquitetura resumida

```text
doc_assistente.py
  |-- interface_rrt.py
  |     |-- automacao_rrt_cau_definitiva.py
  |     |-- converter_lote_formularios.py
  |     |-- history_store.py / rrt_records.py
  |     `-- descritivo e memoriais
  |-- nr_interface.py -> nr_certificados.py
  `-- antichamas_interface.py -> antichamas_generator.py

app_runtime.py -> resolve caminhos em modo fonte e no pacote portatil
```

Mais detalhes em [docs/ARQUITETURA.md](docs/ARQUITETURA.md).

## Executar localmente

O menu e as regras offline podem ser estudados sem acessar nenhum portal externo.

```powershell
py -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
pip install -r requirements.txt
playwright install chromium
python doc_assistente.py
```

Alguns fluxos dependem de templates privados, Microsoft Word ou LibreOffice e credenciais autorizadas. Esses recursos foram deliberadamente removidos desta versao publica.

## Configuracao demonstrativa

Dados especificos da empresa e do profissional nao ficam fixos no codigo publico. No PowerShell, eles podem ser definidos apenas para a sessao atual:

```powershell
$env:DOC_ASSISTENTE_EMPRESA_CONTRATADA = "EMPRESA DEMONSTRACAO LTDA"
$env:DOC_ASSISTENTE_PROFISSIONAL_NOME = "PROFISSIONAL DEMONSTRACAO"
$env:DOC_ASSISTENTE_PROFISSIONAL_REGISTRO = "CAU A000000-0"
```

Chaves e senhas nunca devem ser colocadas no Git. A aplicacao de producao usa armazenamento protegido por usuario no Windows.

## Testes

```powershell
python -m compileall -q .
python -m unittest discover -s tests -v
python tools/check_public_repo.py
```

## Limites desta versao

- Nao execute operacoes reais em portais sem autorizacao e revisao humana.
- Mudancas no portal externo podem exigir atualizacao dos seletores.
- Os calculos e documentos tecnicos exigem validacao por profissional habilitado.
- A copia publica demonstra arquitetura e engenharia de software; nao substitui o pacote operacional.

## Motivacao e aprendizados

O projeto nasceu de uma necessidade operacional real e evoluiu para uma plataforma modular. Os principais desafios foram tornar uma SPA externa automatizavel com seguranca, preservar o contexto de varios clientes no mesmo lote, gerar documentos em formatos diferentes e impedir repeticoes apos resultados incertos.

## Publicacao

O passo a passo para criar o repositorio e enviar esta pasta esta em [TUTORIAL_PUBLICAR_NO_GITHUB.md](TUTORIAL_PUBLICAR_NO_GITHUB.md).

## Uso do codigo

Repositorio publicado para avaliacao de portfolio. Consulte [LICENSE.md](LICENSE.md) antes de reutilizar o codigo.
