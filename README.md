# Fiscal Pixel Manager (primeira versão)
## Gerar o .exe (Windows)
1. Instale o Python 3.12 (python.org).
2. Dê duplo clique em `gerar_exe.bat` (precisa de internet).
3. Abra `dist\FiscalPixelManager.exe`. Os dados são criados ao lado dele; mova-o para uma pasta própria antes de usar.

## Uso
Aba Validação: planilha (opcional), XMLs das notas (inclua XMLs de evento de cancelamento, se houver), XMLs de referência (opcional), Comparar.
Prazo, tolerância e padrões de série: `settings.json`.
APROVADA exige série e cliente/CNPJ conferidos. A situação vem do XML; não é consulta atual à SEFAZ.

## Ainda não incluído
- Download via Tributum e SEFAZ (dependem de API/autorização do fornecedor e certificado digital)
- Leitura automática das pastas de entrada, PDF/DANFE
- Telas de clientes, conexões e restauração de backup; gráficos completos; prazo por cliente/nota

## Versão 2: Tributum
Salve usuário e senha em Configurações (a senha fica no Gerenciador de Credenciais do Windows) e use Conectar e abrir (requer Microsoft Edge).
O download das notas é feito por você na janela; o programa organiza os XMLs e ZIPs recebidos. Não emite notas.
A pasta `sessao_tributum` guarda seu login: não a compartilhe.
"OBSOLETA" é o prazo interno configurado, não validade fiscal. Fonte VT323: licença em assets/OFL.txt.
