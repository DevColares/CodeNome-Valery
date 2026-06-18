# Valery — Comparador de Planilhas

**Valery** é uma ferramenta desktop moderna e eficiente projetada para cruzar dados entre duas planilhas Excel (.xlsx) ou CSV. Ela permite identificar correspondências entre registros e detectar divergências de forma automatizada, utilizando o poder da biblioteca Pandas para processamento de dados.

---

## 🚀 Como usar

### 1. Preparação das Planilhas
Certifique-se de que suas planilhas (A e B) tenham colunas que possam servir como "chave" (ex: Código do Produto, CPF, ID).

### 2. Carregando os Arquivos
- Abra o `main.exe`.
- **Planilha A (Principal)**: Arraste seu arquivo para a zona de drop "A" ou clique para selecionar. Esta é a sua base de referência.
- **Planilha B (Comparação)**: Arraste o segundo arquivo para a zona de drop "B". Estes são os dados que você deseja conferir contra a Planilha A.

### 3. Configuração de Colunas
Após carregar as planilhas, selecione:
- **Coluna (chave)**: A coluna que contém o identificador único (ex: Código).
- **Coluna (confirmação)**: Opcional. Uma segunda coluna para validar se a descrição ou nome também coincide.

### 4. Cruzamento de Dados
Clique no botão **CRUZAR PLANILHAS**. 
- O terminal na parte inferior mostrará o progresso em tempo real.
- As estatísticas no topo serão atualizadas com o total de linhas e o número de correspondências encontradas.

### 5. Exportação
Após o processamento, clique em **EXPORTAR RESULTADOS COMPLETOS**.
- Escolha o formato (**Excel** ou **CSV**).
- Escolha o filtro:
    - *Todos os resultados*: Gera uma planilha completa com os dados cruzados.
    - *Somente match exato*: Apenas o que foi encontrado em ambos os lados.
    - *Somente nomes divergentes*: Identifica onde o código é igual, mas o nome/descrição é diferente.

---

## 🛠️ Tecnologias Utilizadas
- **Backend**: Python 3.12 + Pandas (Motor de processamento).
- **Frontend**: HTML5, CSS3 (Vanilla) e JavaScript.
- **Interface**: PyWebView (Janela nativa).
- **Executável**: PyInstaller.

---

## 📦 Como gerar o executável (.exe)
Se você for um desenvolvedor e quiser gerar uma nova versão do executável:

1. Instale as dependências:
   ```bash
   pip install -r requirements.txt
   pip install pyinstaller
   ```
2. Execute o comando de build:
   ```bash
   pyinstaller main.spec --noconfirm
   ```
3. O novo executável estará na pasta `dist/`.

---

## 📄 Licença
Desenvolvido por **Andelison Colares VD Japiim**. Uso livre para fins de produtividade.
