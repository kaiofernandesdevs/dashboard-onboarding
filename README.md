# Painel de onboarding

Aplicação local em Python para importar o Excel de onboarding e acompanhar entregas, logística, solicitações de máquina e termos. A planilha pode ser importada novamente pelo botão **Importar Excel** para atualizar os números.

## Executar no Windows

Use **Extrair Tudo** no Windows e abra o terminal na pasta extraída, onde devem estar juntos `app.py`, `dashboard.html` e `requirements.txt`. Execute com Python 3.10 ou mais recente.

```powershell
py -m pip install -r requirements.txt
py app.py
```

Abra [http://127.0.0.1:8501](http://127.0.0.1:8501) e importe o arquivo Excel. Para já iniciar com uma planilha, informe seu caminho.

```powershell
py app.py "C:\Planilhas\ONBOARDING DEZEMBRO 2026.xlsx"
```

Em Linux ou macOS, troque `py` por `python3`. A opção `--porta 8502` permite trocar a porta.

Se aparecer um erro ao abrir `dashboard.html`, confira se o arquivo está na mesma pasta que `app.py` e se o nome termina em `.html`. No Prompt de Comando, `dir /b dashboard*` mostra o nome completo, incluindo a extensão.

## Como ler os números

- As abas operacionais são reconhecidas pelos cabeçalhos. A aba de credenciais é ignorada. O arquivo é lido localmente, e os campos de credenciais, nomes e telefones ficam fora da resposta do painel.
- A seção **Equipamentos** apresenta as entregas confirmadas, os notebooks em trânsito e os que chegaram à localidade.
- **Chamados logísticos** usa os IDs da coluna de movimentação. Quando a linha não tem um ID ali, usa **CHAMADO PROCESSO LOGÍSTICO**. A tabela mostra a origem e quantos registros do recorte estão vinculados a cada chamado.
- **Solicitações de máquina** usa a coluna **CHAMADOS**. A situação vem de **STATUS CHAMADO**. IDs repetidos contam uma vez por categoria. Status em branco ou sem vínculo inequívoco aparece como **Status não informado**. Status conflitantes aparecem como **Status divergente**.
- **Status dos termos** usa **STATUS TERMO**, com as categorias **Assinado**, **Pendente**, **Validar serial**, **Status não informado** e **Outro status**. Uma linha operacional conta como um registro de termo, com exceção de admissões postergadas, exclusões, duplicidades, cancelamentos e registros somente de configuração. O detalhamento mostra o valor original da planilha.
- Aba, UF e data de admissão filtram todos os indicadores. A busca e o seletor de status filtram a tabela ativa.

O pacote contém o aplicativo e as instruções de execução. Use o Excel original como entrada.
