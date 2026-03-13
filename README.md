# 🚀 Robô de Disparo de E-mails - Admissão (Posições Ocupadas)

Um aplicativo Desktop desenvolvido em Python para automatizar a comunicação entre a área de Admissão e os Gestores, notificando-os de forma escalável quando a vaga de um candidato já se encontra ocupada no organograma da empresa.

## 🎯 Por que este projeto existe?

Anteriormente, a área de Admissão dependia de um fluxo criado no Power Automate para realizar esses avisos. No entanto, a automação em nuvem apresentava instabilidades frequentes, travamentos e dificuldade na personalização das mensagens.

Após o sucesso do robô da área de Benefícios, este projeto foi criado para trazer a operação para um ambiente Desktop independente em Python. O resultado é uma ferramenta ultrarrápida, imune a quedas de servidor de nuvem, com leitura inteligente de dados e uma interface gráfica amigável que devolveu o controle total para a equipe de Admissão.

## ✨ Funcionalidades (Evolução V2)
* **Rastreamento Dinâmico de Cabeçalho:** O algoritmo `(pandas + openpyxl)` escaneia a planilha como um radar. Não importa se o usuário inseriu linhas ou colunas em branco no topo da planilha, o robô encontra o cabeçalho automaticamente e alinha os dados.
* **Variáveis Dinâmicas (Tags):** Permite o uso das tags {nome}, {primeiro_nome}, {posicao} e {filial} tanto no corpo do e-mail quanto no Assunto, gerando mensagens 100% personalizadas.
* **Cópia de Segurança Automática (Auto-Backup):** Ao iniciar o disparo, o sistema clona a base de dados original (_Copia_Segura) e trabalha nela, garantindo risco zero de corrupção dos dados da área.
* **Suporte a Checkboxes do Excel:** A coluna de disparo reconhece tanto digitação manual ("X", "V", "SIM") quanto caixas de seleção nativas do Excel (TRUE/FALSE).
* **Cópia Oculta e CC:** Lê a coluna de gestores/BPs na planilha e os insere automaticamente em Cópia (CC) no Outlook.
* **Interface Gráfica (GUI):** Tela moderna construída com `ttkbootstrap`, com campos de edição de texto e painel de configuração de e-mail remetente.

## 🛠️ Tecnologias Utilizadas
* **Python 3**
* **Pandas** (Leitura matricial e higienização de dados em massa)
* **OpenPyXL** (Mapeamento de coordenadas e gravação de status em tempo real)
* **PyWin32** (Integração COM para controle do Microsoft Outlook em background)
* **ttkbootstrap** / Tkinter (Interface gráfica de usuário)

## 📋 Estrutura Esperada da Planilha
O robô lê automaticamente a aba `ativa` do arquivo Excel. Ele rastreará as colunas abaixo (geralmente localizadas a partir da *Linha 3*):
* `Nome` (Nome do candidato)
* `Filial`
* `Posição`
* `Email` (Destinatário principal)
* `cc` (E-mails em cópia, separados por ponto e vírgula)
* `Status` (Onde o robô gravará "Enviado" ou "Não Encontrado")
* `Enviar` (Pode ser preenchido com um Checkbox do Excel, ou com a letra "X")


## 🚀 Como executar o projeto (Ambiente de Desenvolvimento)


1. **Clone o repositório:**

```bash
git clone https://github.com/SEU_USUARIO/SEU_REPOSITORIO.git
cd SEU_REPOSITORIO
```
Crie e ative o ambiente virtual:

```bash
python -m venv .venv
```

# No Windows:
```bash
.venv\Scripts\activate
```
Instale as dependências:

```bash
pip install pandas openpyxl pywin32 ttkbootstrap pillow
```
Execute o aplicativo:

```bash
python app_email_admissao.py
```

Nota de Ambiente: É necessário ter o aplicativo Desktop do Microsoft Outlook instalado e configurado na máquina para que os disparos ocorram.
