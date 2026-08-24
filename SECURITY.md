# Seguranca

## Dados que nunca devem entrar no repositorio

- Senhas do SICCAU ou de qualquer outro servico.
- Chaves da OpenAI, tokens do GitHub ou arquivos `.env` reais.
- CPF, CNPJ, endereco, telefone ou e-mail de clientes reais.
- Formularios preenchidos, RRTs, boletos, certificados e logs de producao.
- Arquivos protegidos gerados pela DPAPI do Windows.

## Antes de cada publicacao

Execute:

```powershell
python tools/check_public_repo.py
git status --short
git diff --cached --stat
```

Leia a lista completa de arquivos antes de confirmar o commit.

## Relato de vulnerabilidade

Depois da publicacao, use o recurso **Security > Report a vulnerability** do GitHub para relatos privados. Nao publique credenciais ou dados pessoais em Issues.

## Escopo operacional

O uso de automacao em sistemas externos exige conta autorizada, respeito aos termos aplicaveis e revisao humana antes de operacoes com efeito real.

