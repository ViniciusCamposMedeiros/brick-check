# Brick Check

Controle de peças de conjuntos LEGO: mostra o que falta em cada conjunto e gera a lista para comprar. Roda todo no navegador, sem servidor e sem cadastro.

**[Abrir a demonstração](https://viniciuscamposmedeiros.github.io/brick-check/)** e clicar em "Ver exemplo". Não precisa de chave nem de cadastro.

![Coleção com o progresso de cada conjunto](docs/colecao.jpg)

## O que faz

- **Confere conjuntos:** busca a lista de peças no Rebrickable e marca o que você já tem.
- **Junta o que falta:** soma as peças de todos os conjuntos e exporta em Excel com imagens, CSV ou PDF.
- **Sugere trocas:** mostra como completar um conjunto com peças de outro.
- **Reconhece peças por foto:** usa o Brickognize para sugerir peça e cor.
- **Imprime manuais:** baixa o PDF da LEGO e reorganiza as páginas para imprimir em A4 como livreto.
- **Protege os dados:** faz backup em arquivo e nunca grava uma coleção vazia por cima de um backup com dados.

A lista completa está em [docs/FUNCIONALIDADES.md](docs/FUNCIONALIDADES.md).

![Lista de peças faltando em toda a coleção](docs/faltando.jpg)

## Como rodar

1. Sirva a pasta com qualquer servidor estático:

   ```powershell
   python -m http.server 5517
   ```

2. Abra http://localhost:5517.
3. Para só conhecer o site, clique em **Ver exemplo**. Para usar com seus conjuntos, clique na engrenagem e cole sua chave da API do [Rebrickable](https://rebrickable.com/users/profile/settings/#api), que é gratuita.

A chave e a coleção ficam só no seu navegador. O arquivo de backup inclui a chave, então não o compartilhe.

## Como foi feito

HTML, CSS e JavaScript puros, sem framework e sem etapa de build. Os dados ficam no `localStorage`, e os manuais em PDF, no IndexedDB.

| Serviço | Uso |
|---|---|
| [Rebrickable](https://rebrickable.com/api/) | conjuntos, peças e cores |
| [Brickognize](https://brickognize.com/) | reconhecimento de peças por foto |
| LEGO | manuais oficiais em PDF |
| weserv.nl | miniaturas no Excel |
| ExcelJS e pdf-lib | geração de planilhas e PDFs |

## Uso de IA

Quase todo o código foi gerado com assistentes de IA.

## Licença

[MIT](LICENSE)

---

Projeto pessoal, sem vínculo com o Grupo LEGO. LEGO é marca registrada do Grupo LEGO.
