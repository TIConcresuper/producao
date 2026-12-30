# Assertividade: programação x produção

Página que importa a planilha do ERP (RFNF212), remove as linhas vazias e os cabeçalhos repetidos, calcula as diferenças em minutos e os totais (aderência à programação e índice de pontualidade) e gera um Excel com as abas dados, Diferenças e Totais.

Não tem servidor nem banco de dados: tudo roda no navegador de quem abre a página, e a planilha importada não é enviada para lugar nenhum.

## Publicar no GitHub Pages

1. No GitHub, crie um repositório chamado `assertividade`, sem README.
2. No terminal do VS Code, dentro desta pasta:

   ```
   git init
   git add .
   git commit -m "Página de assertividade"
   git branch -M main
   git remote add origin https://github.com/SEU-USUARIO/assertividade.git
   git push -u origin main
   ```

3. No repositório, abra Settings > Pages. Em Source, escolha "Deploy from a branch". Em Branch, escolha `main` e `/ (root)`. Clique em Save.
4. Depois de alguns minutos, o endereço aparece no topo dessa mesma tela: `https://SEU-USUARIO.github.io/assertividade/`

## Atualizar

```
git add .
git commit -m "O que mudou"
git push
```

A página publicada se atualiza sozinha em alguns minutos. Se não mudar, use Ctrl+F5.

## Onde fica cada coisa

| Arquivo | Para que serve |
|---|---|
| `index.html` | Estrutura e textos da página |
| `css/estilo.css` | Cores, fontes e layout (as cores ficam no começo do arquivo) |
| `js/calculo.js` | Leitura da planilha, limpeza das linhas repetidas do ERP e cálculos. Os limites de 5 e 15 minutos estão nas primeiras linhas |
| `js/exportar.js` | Montagem do Excel baixado |
| `js/app.js` | Botões, janela do título, tabela e tema |
| `js/lib/` | Bibliotecas prontas (SheetJS 0.18.5 e ExcelJS 4.4.0). Não editar |
| `img/` | Emblema, ícone e foto |

## Cuidado

A página publicada pode ser aberta por qualquer pessoa que tenha o endereço. Nunca coloque planilhas com dados reais nesta pasta: o `.gitignore` já impede o envio de arquivos Excel e CSV.
