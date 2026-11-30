# Ponto da Equipe

App de registro de ponto feito com Google Apps Script e Google Planilhas. Projeto idealizado por mim e desenvolvido com assistência do Claude Code.

## Funcionalidades

- Registro de entrada e saída com nome e PIN
- Inclusão manual de horário esquecido
- Edição e exclusão de registros, com histórico na planilha
- Relatórios por dia, semana e mês
- Tema claro e escuro

## Instalação

1. Crie uma planilha Google e abra **Extensões → Apps Script**.
2. Cole `Codigo.gs` no arquivo de código.
3. Crie um arquivo HTML chamado `Index` e cole `Index.html`.
4. Execute a função `configurar` e autorize o acesso.
5. Na aba **Equipe**, preencha nome e PIN.
6. Em **Implantar → Nova implantação → App da Web**, escolha quem executa (**Eu**) e quem pode acessar.

## Cuidados

Não versione o link do app publicado, nomes, PINs, horários ou exportações da planilha.

Este app é um controle interno e não é um registrador de ponto homologado (Portaria 671).
