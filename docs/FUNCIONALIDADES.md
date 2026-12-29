# Brick Check: funcionalidades em detalhe

Controle de peças de conjuntos LEGO usando a API do [Rebrickable](https://rebrickable.com/api/v3/docs/).
Site estático (HTML + CSS + JS puro), sem build e sem servidor próprio. Os dados ficam no `localStorage` do navegador.

## Como rodar

Abra a pasta com um servidor estático (ex.: Live Server do VS Code) ou:

```powershell
python -m http.server 5517
```

e acesse http://localhost:5517.

Na primeira vez, clique na engrenagem e cole sua chave da API do Rebrickable
(gratuita em rebrickable.com → Settings → API).

## Funcionalidades

- **Coleção**: cards com imagem, progresso e % faltando; busca e filtro (todos / incompletos / completos).
- **Adicionar conjunto**: busca por número ou nome; pacote (ou automático), várias cópias e observação.
- **Conjuntos de outras marcas** (TUDO etc.): em "Adicionar conjunto" → "Adicionar à mão". Informe marca, nome,
  código (opcional) e total de peças, e anote só as peças que faltam (descrição, cor, código opcional e
  quantidade). Com o código da peça (ex.: 3001) ou o número do elemento LEGO, a descrição e a imagem vêm do
  Rebrickable (o elemento já traz a cor). As cores são as do Rebrickable, em inglês (a lista completa é baixada
  uma vez e guardada por 30 dias). Sem o código, toque na câmera ao lado do campo (ou cole uma imagem com
  Ctrl+V, ou arraste a imagem): a foto vai para o Brickognize (serviço gratuito de reconhecimento de peças LEGO),
  que devolve até 6 peças parecidas e a cor provável. Com 70% de certeza ou mais a primeira já é preenchida; as
  outras ficam a um toque. A cor só é preenchida com 50% ou mais. Peças exclusivas da marca não são
  reconhecidas. As demais ficam numa linha "Outras peças". Na página do conjunto: "Anotar peça que falta",
  lápis para editar/tirar da lista e "Editar conjunto" (vale para todas as cópias). Ficam de fora: Trocas,
  Modelos de montagem/MOCs, Conferir peças e a busca de manual no site da LEGO (dá pra enviar um PDF próprio).
- **Pacotes**: cada conjunto fica em um "Pacote N" (editável na página do conjunto). A coleção é agrupada por
  pacote, com peças e manuais pendentes de cada um.
- **Verificação concluída**: botão no fim da página do conjunto. Depois de clicado, qualquer alteração nele
  (−/+/✓, tudo encontrado, conferir peças, modelo, pacote, observação, manuais, trocas) pergunta antes
  "Você está alterando a peça do lego certo?", mostrando nome e pacote. Ao confirmar, a edição fica liberada até
  clicar de novo no botão. Conjuntos verificados mostram o selo "Verificado".
- **Manual em bom estado?**: caixa por manual (3 em 1 = uma por livreto). Manual não marcado aparece na aba
  Faltando com atalho "Imprimir em A4", link do PDF e "Está bom".
- **Trocas**: sugere passar peças dos pacotes de número maior para os de número menor, sempre completando
  primeiro o menor pacote (cópias do mesmo conjunto primeiro; reservas não são sugeridas, pois ficam todas num pote só e já são usadas antes de marcar a peça como faltando; opção de usar
  outros conjuntos). Dá pra aplicar cada troca ou um grupo inteiro de uma vez.
- **Conjunto**: lista de peças (inclui peças das minifiguras) com − / + / ✓, abas Peças / Faltando / Reservas,
  busca, apelido editável, "Tudo encontrado", "Adicionar outra cópia", remover.
- **Modelos de montagem** (ex.: Creator 3 em 1): cadastre os outros modelos de um conjunto
  (à mão, peça por peça, ou importando o "Rebrickable CSV" de um Alternate Build: Inventory → Export Parts) e escolha, por cópia, qual modelo ela representa. A contagem passa
  a considerar só as peças daquele modelo (reservas da mesma peça/cor também contam) e o card avisa quando
  "dá pra montar" outro modelo com as peças atuais. Os modelos valem para todas as cópias do mesmo conjunto.
- **Ver MOCs possíveis** (em "Modelo de montagem"): a API do Rebrickable não dá acesso a MOCs, então o Brick
  Check baixa um "Rebrickable CSV" com as peças que a cópia tem agora (reservas incluídas, faltantes de fora).
  Importe como Part List no Rebrickable (My LEGO → Parts) e use a página Build para ver quais MOCs dá pra montar
  e o que falta em cada um. Depois, importe o CSV do MOC escolhido em "Cadastrar modelo".
- **Manuais (PDF)**: ao adicionar um conjunto, o manual oficial é baixado automaticamente do site da LEGO
  (página pública de instruções + CDN, que libera CORS). Em conjuntos Creator 3 em 1 (tema 672 do Rebrickable),
  o livreto 1 vai para o modelo principal e os outros são anexados conforme os modelos são cadastrados. Na janela
  "Manual (PDF)" dá pra ver as capas dos livretos e reatribuir; vários livretos no mesmo modelo viram um PDF só.
  Também dá pra enviar um PDF próprio. Os PDFs ficam no IndexedDB do navegador (não entram no backup JSON).
- **Exportar em A4**: reorganiza o manual com 2 páginas por lado da folha ("corta e empilha"): imprimir frente e
  verso (borda longa, 100%) → cortar a pilha ao meio → pôr a metade com a página 1 sobre a outra → grampear.
  As folhas do PDF saem sempre em pé (no modo lado a lado o conteúdo vai girado via /Rotate), então o driver não
  gira nada sozinho; o verso já sai girado/trocado para ler certo ao virar na borda longa. Por padrão as páginas
  ficam no **tamanho original** do manual (o PDF da LEGO tem o tamanho real), com marcas nos cantos para aparar.
  "Folha de teste" gera 1 folha com 1/2 e setas; se o verso vier de cabeça para baixo, "Girar o verso 180°"
  (fica salvo nas configurações). Usa pdf-lib (cdnjs).
- **Conferir peças**: modo guiado peça por peça, com atalhos de teclado.
- **Faltando**: todas as peças faltando de todos os conjuntos, com "Mais necessárias" agregadas.
- **Exportar**: Excel com imagens (ExcelJS), CSV (`;` + UTF-8 para Excel em PT-BR), Imprimir/PDF.
- **Backup automático em arquivo** (Chrome/Edge): escolha um arquivo `.json` uma vez (de preferência em pasta
  do OneDrive/Google Drive) e cada mudança é gravada nele. Ao reabrir o site, um clique em "Reativar backup"
  libera a gravação. Se os dados do navegador sumirem, o site oferece restaurar do arquivo — e nunca grava uma
  coleção vazia por cima de um backup com dados. Os manuais da LEGO são baixados de novo após restaurar.
- **Backup manual**: exportar/importar JSON nas configurações (conjuntos, modelos e chave da API; os PDFs não entram).

> Os dados do navegador ficam presos ao endereço do site: `localhost:5517`, `127.0.0.1:5500` (Live Server) e
> abrir o `index.html` direto são "sites" diferentes, cada um com a sua coleção. Use sempre o mesmo endereço.

## Arquivos

- `index.html` — estrutura
- `styles.css` — visual
- `app.js` — API, estado, telas, exportações

Observação: o CDN de imagens do Rebrickable não libera CORS, então no Excel as miniaturas
são baixadas via `images.weserv.nl` (proxy público de redimensionamento).
