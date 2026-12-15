# MyEssence Aromas: Loja Virtual

Loja virtual da **MyEssence Aromas**, perfumaria artesanal de São Bernardo do Campo (SP). O projeto tem loja com checkout por Pix e um painel administrativo (pasta [`painel/`](painel/)).

## Tecnologias

- **Front-end:** HTML, CSS e JavaScript puro, sem frameworks (SPA com navegação por hash)
- **Back-end:** Google Apps Script publicado como Web App, funcionando como API
- **Banco de dados:** Google Sheets · **Fotos:** Google Drive
- **Hospedagem:** Cloudflare Pages, com deploy contínuo a partir deste repositório

## Funcionalidades da loja

- Vitrine responsiva inspirada em Sephora e Boticário, com menu lateral de categorias e carrossel de destaques
- 76 produtos em 7 linhas: perfumes femininos e masculinos, kits e presentes, casa e ambiente, velas, corpo e banho, lembrancinhas
- Opções de tamanho e aroma com preço variável, e produtos sob consulta
- Busca com sugestões em tempo real, favoritos, vistos recentemente, quiz olfativo e guia de famílias olfativas
- Sacola com frete e prazo calculados por CEP (motoboy por região ou Correios)
- Pagamento por **Pix** com BR Code (padrão EMV com CRC16) e QR Code gerado no navegador
- Pedido salvo na planilha pela API e enviado ao WhatsApp da loja
- Assistente virtual por regras: calcula frete pelo CEP, indica perfumes por estilo e encaminha dúvidas ao WhatsApp
- Fotos otimizadas em WebP, recortadas e centralizadas com Python (Pillow)

## Painel administrativo

Login com 3 cargos, dashboard, produtos com upload de fotos, estoque, pedidos e usuários. Detalhes em [`painel/README.md`](painel/README.md).

## Autor

Projeto desenvolvido por **phgramatico-sys**, estudante de Engenharia de Software.
