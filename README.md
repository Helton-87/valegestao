# Vale | Gestão Financeira

PWA estático para importar planilhas XLSX, CSV ou XLS, acompanhar o dashboard e compartilhar lançamentos filtrados em PNG.

## Executar

Sirva a pasta `dist/` por HTTPS. Para testar localmente, execute `python -m http.server --directory dist 8000` e abra `http://localhost:8000`.

Use a opção de instalação do navegador. No iPhone, abra o site no Safari e escolha **Compartilhar** › **Adicionar à Tela de Início**.

Após um primeiro acesso online com o cache concluído, a interface e a importação de arquivos locais funcionam offline. Os lançamentos ficam em memória e a planilha precisa ser importada novamente depois de fechar ou recarregar a página.

## Faturamento

Abra **Faturamento** e selecione **Adicionar XMLs** para importar NF-e e NFC-e autorizadas, ou eventos de cancelamento aceitos. O histórico do faturamento é salvo no navegador. Os XMLs podem ser extraídos de pacotes RAR antes de importar. Os PDFs podem ficar no Drive para consulta.

Para conectar uma pasta privada, ative a Google Drive API no Google Cloud e crie um cliente OAuth do tipo **Aplicativo da Web** com a origem HTTPS do Vale em **Origens JavaScript autorizadas**. Se o aplicativo OAuth estiver em teste, adicione sua conta Google aos usuários de teste. Em **Faturamento › Google Drive**, cole o link da pasta e o ID público do cliente. A autorização de leitura ocorre na conta Google. O Vale verifica XMLs avulsos diretamente na pasta a cada cinco minutos enquanto estiver aberto e autorizado. Ao expirar a autorização ou reabrir o app, reconecte a conta.
