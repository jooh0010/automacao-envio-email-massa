# AutoMail Pro

AutoMail Pro é uma aplicação de desktop para automação de marketing por e-mail, construída em Python com uma interface gráfica moderna. A ferramenta permite gerar conteúdo de e-mail com inteligência artificial, enviar campanhas em massa personalizadas via Outlook e monitorar as respostas para análise de sentimento.

## ✨ Funcionalidades

- **Interface Gráfica Intuitiva:** Criada com `tkinter` e `ttkbootstrap` para uma experiência de uso fácil e agradável.
- **🤖 Geração de E-mail com IA:**
  - Utiliza a API do Google Gemini para criar assuntos e corpos de e-mail atraentes.
  - Extrai conteúdo de arquivos PDF para usar como base para a geração de texto.
  - Suporte para tradução de texto e incorporação de palavras-chave.
- **📧 Envio em Massa pelo Outlook:**
  - Lê listas de contatos de planilhas Excel (`.xlsx`, `.xls`).
  - Personaliza e-mails em massa usando placeholders como `{{nome}}`.
  - Envia e-mails diretamente através do cliente Outlook instalado no Windows.
- **📊 Teste A/B:**
  - Permite enviar duas versões diferentes do mesmo e-mail (assunto e corpo) para testar qual gera mais engajamento.
- **📎 Anexos e Imagens:**
  - Suporte para adicionar anexos e incorporar imagens no corpo do e-mail.
- **📈 Monitoramento de Respostas:**
  - Conecta-se à caixa de entrada do Outlook para verificar respostas dos contatos.
  - **Análise de Sentimento:** Usa `TextBlob` para analisar o sentimento das respostas (positivo, negativo, neutro).
- **📋 Relatórios:**
  - Gera relatórios em Excel com o status de envio de cada e-mail e os resultados do monitoramento.

## ⚙️ Requisitos

Para executar a aplicação, você precisará ter o Python instalado, assim como as seguintes bibliotecas:

- `pandas`
- `openpyxl`
- `PyPDF2`
- `pywin32`
- `requests`
- `ttkbootstrap`
- `deep-translator`
- `textblob`
- `nltk`

## 🚀 Instalação e Configuração

1.  **Instale as dependências:**
    Abra o terminal (prompt de comando) e execute o seguinte comando para instalar todas as bibliotecas necessárias:
    ```bash
    pip install pandas openpyxl PyPDF2 pywin32 requests ttkbootstrap deep-translator textblob nltk
    ```

2.  **Configure a API do Google Gemini:**
    - A aplicação requer uma chave de API do Google Gemini para a funcionalidade de geração de e-mail.
    - Você pode inserir a chave diretamente na interface da aplicação ou, para um uso mais seguro, configurá-la como uma variável de ambiente do sistema com o nome `GEMINI_API_KEY`.

3.  **Microsoft Outlook:**
    - É necessário ter o Microsoft Outlook instalado e configurado no seu computador com Windows, pois a aplicação o utiliza para enviar os e-mails.

## Como Usar

1.  **Execute o Script:**
    Salve o código como `enviodeemail.py` e execute-o através do terminal:
    ```bash
    python enviodeemail.py
    ```

2.  **Gerar E-mail com IA (Opcional):**
    - Vá para a aba **"🤖 Gerar E-mail com IA"**.
    - Insira sua chave da API do Gemini, se ainda não tiver configurado.
    - Selecione um arquivo PDF para servir de contexto.
    - Escolha o estilo e adicione palavras-chave.
    - Clique em **"Selecionar e Gerar"**. O título e o corpo do e-mail serão criados pela IA.

3.  **Enviar E-mails em Lote:**
    - Vá para a aba **"📧 Envio em Lote"**.
    - Se você gerou um e-mail com IA, pode copiá-lo para o "Conteúdo A".
    - Carregue sua planilha de contatos (deve conter as colunas "Email" e "Nome").
    - Preencha o assunto e o corpo do e-mail. Use `{{nome}}` para personalização.
    - Se desejar, configure um Teste A/B, adicione anexos ou imagens.
    - Clique em **"🚀 Iniciar Envio"**.

4.  **Monitorar Respostas:**
    - Vá para a aba **"📊 Monitorar Respostas"**.
    - Carregue a planilha de contatos que você usou para o envio.
    - Clique em **"🔎 Iniciar Monitoramento"** para buscar e analisar as respostas na sua caixa de entrada.
    - Ao final, salve o relatório gerado.
