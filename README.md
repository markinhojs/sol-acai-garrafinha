# Sol Açaí na Garrafinha — versão pública ligada

Padrão LDE/LDA/Espetinho: site estático + Google Sheets/Apps Script.

## Já pronto
- Planilha: https://docs.google.com/spreadsheets/d/1q2APybxzIs66uab0QL29ttNMa5zL21TrE5ujazQsZac/edit
  Abas Pedidos, Clientes, Estoque (5 de cada sabor, teste), Config, Ouvidoria.
- `index.html` + `assets/`: cliente pede, número do pedido, status em 4 etapas
  buscável, cadastro nome+telefone+palavra-chave, selos, um desconto por
  pedido (combo/Natal até 25/12/Amigo Fiel/décima grátis/cupom), taxa R$ 1,
  Solzinho secretário, ouvidoria, selo nas fotos, pouco texto.
- `Code.gs`: backend completo. Palavra-chave gravada só como hash.
  Monitoramento exige senha das Propriedades do script (ADMIN_PASSWORD).

## Falta para ligar em tempo real (manual, conta do José)
1. script.google.com → novo projeto → colar `Code.gs`.
2. Configurações do projeto → Propriedades do script → `ADMIN_PASSWORD` = senha do monitoramento.
3. Implantar → App da Web → executar como eu → qualquer pessoa → copiar URL `/exec`.
4. Colar a URL em `API_URL` no `index.html`.
5. GitHub: criar repo `markinhojs/sol-acai-garrafinha`, subir `index.html`+`assets/`,
   Settings → Pages → branch main. Link: https://markinhojs.github.io/sol-acai-garrafinha/
   (GitHub não estava conectado nesta sessão; por isso não foi publicado direto.)

Enquanto `API_URL` estiver vazio, o site roda em demonstração neste aparelho
(pedido gera número e status localmente, sem cair na planilha).

## Limitações honestas
- Sem a implantação do Apps Script, não há tempo real entre aparelhos.
- Senha do monitoramento é simples; quem tiver a senha vê pedidos/clientes.
  Não compartilhar o link `#monitor` nem a senha.
- Acompanhamento por número não mostra endereço/telefone.
- Espetinho do JB não foi apagado nem alterado.
