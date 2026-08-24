# Tutorial: publicar o DOC Assistente no GitHub

A pasta preparada para publicacao e:

```text
C:\programacao_enzo\portfolio\doc-assistente-publico
```

Nao publique a pasta operacional original. Ela contem builds, testes e documentos que nao pertencem ao portfolio.

## Metodo recomendado: GitHub Desktop

O GitHub Desktop ja esta instalado neste computador.

### 1. Criar ou entrar na conta

1. Acesse [github.com](https://github.com/).
2. Crie uma conta ou entre na conta existente.
3. Escolha um nome de usuario profissional e facil de falar em entrevistas.
4. Ative a verificacao em duas etapas.
5. Coloque foto, nome, cidade, uma descricao curta e o link do LinkedIn.

Nao envie sua senha, token ou codigo de verificacao para outra pessoa.

### 2. Configurar o GitHub Desktop

1. Abra **GitHub Desktop** pelo menu Iniciar.
2. Clique em **File > Options > Accounts**.
3. Clique em **Sign in to GitHub.com**.
4. Autorize pelo navegador.
5. Em **File > Options > Git**, confira seu nome e e-mail.

Para esconder seu e-mail pessoal, ative **Keep my email addresses private** em `GitHub > Settings > Emails` e use o endereco `noreply` fornecido pelo GitHub.

### 3. Adicionar a pasta preparada

1. No GitHub Desktop, clique em **File > Add local repository**.
2. Clique em **Choose**.
3. Selecione:

```text
C:\programacao_enzo\portfolio\doc-assistente-publico
```

4. Clique em **Add repository**.

### 4. Conferir antes do primeiro commit

Na coluna **Changes**, confira os arquivos. Nao deve aparecer nenhum destes itens:

- `dist`, `build`, `Sistema` ou `ms-playwright`;
- documentos `.pdf`, `.docx`, `.xlsx` ou `.xlsm`;
- arquivos `.env`, senhas, chaves ou tokens;
- boletos, RRTs, certificados, logs ou dados de clientes.

O repositorio preparado possui uma verificacao adicional. Abra o PowerShell nessa pasta e execute:

```powershell
python tools/check_public_repo.py
```

Continue somente se aparecer `Auditoria publica concluida sem bloqueios.`

### 5. Criar o primeiro commit

No canto inferior esquerdo do GitHub Desktop:

1. Em **Summary**, escreva:

```text
Publica versao sanitizada do DOC Assistente
```

2. Em **Description**, escreva:

```text
Adiciona codigo, documentacao, testes e exemplos ficticios para portfolio.
```

3. Clique em **Commit to main**.

Um commit e um ponto salvo no historico do projeto.

### 6. Publicar como repositorio publico

1. Clique em **Publish repository**.
2. Use o nome:

```text
doc-assistente
```

3. Use a descricao:

```text
Aplicacao desktop em Python para automacao de RRT, certificados NR e documentos tecnicos.
```

4. **Desmarque** `Keep this code private`.
5. Em Organization, deixe `None` para publicar na sua conta pessoal.
6. Clique em **Publish Repository**.

Depois, abra **Repository > View on GitHub** e confira o README na pagina publicada.

## Acabamento do perfil para curriculo

Na pagina do repositorio:

1. Clique na engrenagem ao lado de **About**.
2. Adicione a mesma descricao curta.
3. Em Topics, adicione:

```text
python tkinter playwright automation desktop-application openpyxl pymupdf sqlite
```

4. Clique em **Save changes**.
5. No seu perfil, abra **Customize your pins**.
6. Fixe `doc-assistente` entre os primeiros projetos.

No curriculo, use algo como:

```text
DOC Assistente - Aplicacao desktop em Python que integra automacao web com Playwright,
processamento de Word/Excel/PDF, SQLite, OpenAI e empacotamento para Windows.
GitHub: https://github.com/SEU_USUARIO/doc-assistente
```

Troque `SEU_USUARIO` pelo seu usuario real.

## Como publicar alteracoes futuras

Depois de modificar os arquivos da copia publica:

1. Abra o GitHub Desktop.
2. Leia a lista em **Changes**.
3. Escreva um resumo curto do que mudou.
4. Clique em **Commit to main**.
5. Clique em **Push origin**.

Nunca copie automaticamente toda a pasta operacional para este repositorio. Traga apenas codigo revisado e execute a auditoria novamente.

## Alternativa pelo PowerShell

Use este metodo somente depois de configurar nome e e-mail no Git:

```powershell
cd "C:\programacao_enzo\portfolio\doc-assistente-publico"
git config --global user.name "SEU NOME"
git config --global user.email "SEU_EMAIL_DO_GITHUB_OU_NOREPLY"
git add .
git status --short
git commit -m "Publica versao sanitizada do DOC Assistente"
git remote add origin https://github.com/SEU_USUARIO/doc-assistente.git
git push -u origin main
```

Na primeira conexao, o Git Credential Manager deve abrir o navegador para autenticar. Use o navegador; nao coloque sua senha do GitHub dentro de arquivos ou comandos.

## Ajuda oficial

- [Adicionar repositorio local ao GitHub Desktop](https://docs.github.com/en/desktop/adding-and-cloning-repositories/adding-a-repository-from-your-local-computer-to-github-desktop)
- [Publicar um projeto existente pelo GitHub Desktop](https://docs.github.com/en/desktop/adding-and-cloning-repositories/adding-an-existing-project-to-github-using-github-desktop)
- [Adicionar codigo local usando Git](https://docs.github.com/en/migrations/importing-source-code/using-the-command-line-to-import-source-code/adding-locally-hosted-code-to-github)
- [Configurar e-mail dos commits](https://docs.github.com/en/account-and-profile/how-tos/email-preferences/setting-your-commit-email-address)

