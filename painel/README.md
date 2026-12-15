# MyEssence Aromas: Painel Administrativo

Painel administrativo da **MyEssence Aromas**, perfumaria artesanal de São Bernardo do Campo (SP). Pelo painel, a equipe gerencia produtos, estoque, pedidos e usuários da loja virtual sem abrir a planilha.

A loja virtual fica na raiz deste repositório.

## Tecnologias

- **Front-end:** HTML, CSS e JavaScript puro, em um único arquivo (`index.html`), sem frameworks
- **Back-end:** Google Apps Script publicado como Web App, funcionando como API (`Codigo.gs`)
- **Banco de dados:** Google Sheets (abas Produtos, Pedidos, Usuários e Log)
- **Armazenamento de fotos:** Google Drive
- **Hospedagem:** Cloudflare Pages

## Funcionalidades

- **Login com 3 cargos:** dono, expedição e atendimento, cada um vendo só o que precisa
- **Primeiro acesso** liberado por código de ativação
- **Dashboard** com indicadores e gráficos de vendas
- **Produtos:** cadastro e edição com upload de fotos (compressão no navegador antes do envio ao Drive)
- **Estoque:** controle por produto, refletido na loja (produto sem estoque aparece como esgotado)
- **Pedidos:** os pedidos feitos na loja chegam ao painel; mudança de status com baixa automática do estoque quando o pedido é marcado como pago
- **Usuários:** cadastro da equipe e definição de cargos
- **Registro de atividades:** histórico de quem alterou o quê
- **Modo demonstração:** se a URL da API estiver vazia, o painel funciona com dados de exemplo

## Segurança

- Senhas armazenadas com hash **SHA-256 + salt**
- Sessões por **token assinado com HMAC-SHA256**; a chave secreta fica nas propriedades do script, fora do código
- Cada ação da API confere o cargo do usuário antes de executar
- A planilha cria e configura sozinha as abas necessárias

## Arquitetura

```
Loja (Cloudflare Pages) ──GET produtos / POST pedido──┐
                                                       ▼
Painel (Cloudflare Pages) ──login, CRUD, fotos──▶ Apps Script (API) ──▶ Google Sheets
                                                       └────────────▶ Google Drive (fotos)
```

## Como rodar o seu

1. Crie uma planilha no Google Sheets e uma pasta no Google Drive para as fotos.
2. Em **script.google.com**, crie um projeto e cole o conteúdo de `Codigo.gs`.
3. No topo do arquivo, preencha `PLANILHA_ID`, `PASTA_FOTOS` e um `CODIGO_ATIVACAO` à sua escolha.
4. Execute a função `configurar` uma vez para autorizar e criar as abas.
5. Clique em **Implantar → Nova implantação → App da Web** (executar como você, acesso: qualquer pessoa) e copie a URL `/exec`.
6. No `index.html`, coloque essa URL em `const API = '...'`.
7. Publique o `index.html` em qualquer hospedagem estática (Cloudflare Pages, Vercel, GitHub Pages).
8. Abra o painel, clique em **Primeiro acesso** e use o código de ativação para criar a conta do dono.

## Autor

Projeto desenvolvido por **phgramatico-sys**, estudante de Engenharia de Software.
