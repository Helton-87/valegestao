# Vale | Gestão Financeira

PWA estático para importar planilhas XLSX, CSV, XLS ou por link do Google Planilhas, acompanhar o dashboard e compartilhar lançamentos filtrados em PNG.

## Executar

Sirva a pasta `dist/` por HTTPS. Para testar localmente, execute `python -m http.server --directory dist 8000` e abra `http://localhost:8000`.

Use a opção de instalação do navegador. No iPhone, abra o site no Safari e escolha **Compartilhar** › **Adicionar à Tela de Início**.

Após um primeiro acesso online com o cache concluído, a interface e a importação de arquivos locais funcionam offline. Os lançamentos ficam em memória e a planilha precisa ser importada novamente depois de fechar ou recarregar a página.
