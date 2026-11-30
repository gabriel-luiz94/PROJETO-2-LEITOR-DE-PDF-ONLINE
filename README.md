- [Baixar CADSuite Web 29.27 (ZIP)](https://raw.githubusercontent.com/gabriel-luiz94/PROJETO-2-LEITOR-DE-PDF-ONLINE/cadsuite-web-v29.27/CADSuite_v29_27.zip)
- [Código-fonte e licença do LibreDWG](https://raw.githubusercontent.com/gabriel-luiz94/PROJETO-2-LEITOR-DE-PDF-ONLINE/cadsuite-web-v29.27/CADSuite_LibreDWG_0.9.6_Fontes_29.27.tar.gz)

Corrige a inicialização do conversor em **Arquivo → Abrir DWG**. Quando a execução em segundo plano estiver indisponível, a página usa o conversor embutido diretamente. Os arquivos são processados no próprio navegador.

Extraia o ZIP e abra `CADSuite_v29_27.html` no navegador. Testamos a abertura com amostras de DWG 2000, 2007 e 2018, incluindo o caso com a execução em segundo plano bloqueada.
