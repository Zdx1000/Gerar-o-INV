# Gerador INV

Aplicacao desktop para gerar a planilha de sincronismo do inventario ciclico a
partir dos arquivos Excel exportados para as pastas `Dados/` e `Config/`.

O fluxo principal le os arquivos de entrada, cruza as informacoes com `pandas`,
gera as abas de analise e exporta o arquivo final em `Sincronismo/`.

## Estrutura do projeto

```text
Gerar-o-INV/
+-- components/
|   +-- ImportarXlsx.py
|   +-- config.py
|   +-- verificadorTime.py
+-- Config/
|   +-- Config.xlsx
+-- Dados/
|   +-- Descricao_Restante_de_Contagem...
|   +-- Enderecos_de_Separacao.xlsx
|   +-- Fila_de_Trabalho_por_Item.xlsx
|   +-- Inventario_Enderecos.xlsx
+-- Sincronismo/
+-- interface.py
+-- servidor.py
+-- abrir_interface.bat
+-- build_executavel.bat
+-- requeriments.txt
```

## Arquivos esperados

Coloque os arquivos de entrada nestas pastas antes de executar:

| Pasta | Prefixo esperado | Finalidade |
| --- | --- | --- |
| `Dados/` | `Descri` | Restante de contagem por item |
| `Dados/` | `Invent` | Inventario por endereco |
| `Dados/` | `Fila_` | Fila de trabalho por item |
| `Dados/` | `Endere` | Enderecos de separacao |
| `Config/` | `Config` | Enderecos que devem ser removidos |

Os arquivos de entrada e saida (`.xlsx`, `.xls`, `.xlsm`, `.csv`) nao sao
versionados por conterem dados operacionais.

## Como executar em desenvolvimento

1. Crie ou ative o ambiente virtual.

```powershell
python -m venv venv
venv\Scripts\activate
```

2. Instale as dependencias.

```powershell
pip install -r requeriments.txt
```

3. Execute a interface.

```powershell
python interface.py
```

Tambem e possivel abrir pelo arquivo:

```powershell
abrir_interface.bat
```

## Como usar a interface

1. Atualize as planilhas em `Dados/` e `Config/`.
2. Abra `Gerador INV`.
3. Confirme no painel se os arquivos foram encontrados.
4. Clique em `Gerar INV`.
5. O arquivo final sera salvo em `Sincronismo/Modulos AAAA-MM-DD.xlsx`.

## Gerar executavel

Para criar o executavel de producao:

```powershell
build_executavel.bat
```

O arquivo sera criado em:

```text
dist/Gerador_INV.exe
```

O script instala o PyInstaller automaticamente caso ele nao esteja disponivel no
ambiente local.

## Distribuicao para outro computador

Para usar em outro computador Windows 64 bits, copie uma pasta com esta
estrutura:

```text
Gerador_INV/
+-- Gerador_INV.exe
+-- Config/
+-- Dados/
+-- Sincronismo/
```

O computador de destino nao precisa ter Python instalado.

As planilhas devem ficar ao lado do executavel nas pastas `Dados/` e `Config/`.
A saida sera criada em `Sincronismo/`.

## Validacao de build

O executavel foi validado com:

```powershell
Gerador_INV.exe --gerar
```

Resultado esperado:

```text
EXIT_CODE=0
Sincronismo/Modulos AAAA-MM-DD.xlsx
```

## Observacoes de producao

- Nao versionar arquivos Excel reais.
- Nao versionar `dist/`, `build/`, `build_exe/` ou arquivos `.spec`.
- Caso o Windows SmartScreen exiba aviso, isso ocorre porque o executavel nao
  possui assinatura digital.
- Para distribuicao formal em ambiente corporativo, recomenda-se assinar o
  executavel ou distribuir via ferramenta interna aprovada.
