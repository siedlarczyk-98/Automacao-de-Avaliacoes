# Automação de Avaliações e Triagem com IA

Este projeto é um script em Python desenvolvido para automatizar a extração, análise e resposta de avaliações de alunos. Ele conecta-se ao Metabase para extrair as avaliações recentes, utiliza a Inteligência Artificial (Maritaca AI) para interpretar os comentários e, por fim, envia notificações e auto-respostas utilizando o SendGrid.

## Funcionalidades

* **Extração de Dados:** Conecta-se à API do Metabase via API Key e faz o download automático dos dados do painel de avaliações.
* **Filtro de Recência:** Isola apenas as avaliações criadas nos últimos 7 dias.
* **Triagem com IA (Escalonamento):** Analisa o texto do aluno e decide se a crítica/dúvida é grave o suficiente para ser enviada para revisão humana da equipe pedagógica.
* **Análise de Sentimento:** Classifica as avaliações não-escaladas como positivas, neutras ou negativas com base na nota (1 a 5) e no texto.
* **Notificação Interna:** Envia um arquivo Excel (`.xlsx`) anexado por e-mail para as analistas com os casos que precisam de atenção.
* **Auto-respostas:** Envia e-mails padronizados (via SendGrid Templates) para os alunos com base no sentimento da avaliação.
* **Arquivamento (Backup):** Mantém um histórico organizado das planilhas brutas e filtradas geradas em execuções anteriores.

---

## Pré-requisitos

Para rodar este script, você precisará ter instalado na sua máquina:

* Python 3.8 ou superior
* Gerenciador de pacotes `pip`

---

## Instalação

1. Clone ou baixe este repositório para a sua máquina.
2. Abra o terminal na pasta do projeto e instale as dependências executando:

pip install -r requirements.txt

## Configuração de Ambiente (.env)
Por questões de segurança, as senhas e chaves de API não ficam no código. 
Crie um arquivo chamado .env na mesma pasta do script e preencha com as suas credenciais:
METABASE_BASE_URL - URL do endpoint dedicado para a API.
METABASE_API_KEY - Chave de API gerada nas configurações do Metabase
METABASE_DASHBOARD_ID - ID do painel numérico onde está a tabela.
SENDGRID_API_KEY - Chave secreta da sua conta SendGrid.
SENDGRID_FROM_EMAIL - E-mail do remetente autorizado no SendGrid.
MARITACA_API_KEY - Chave de API do Maritaca AI (Sabia-4).

## Modo de Teste (DRY RUN)
Antes de enviar e-mails reais para os alunos, é altamente recomendado rodar o script em modo de simulação. 
Para isso, abra o arquivo principal .py e certifique-se de que a variável de teste está ativada: Python DRY_RUN = True
Neste modo, o script fará todo o processamento de dados e consultas à IA, mas os e-mails serão apenas impressos na tela (no terminal) e os arquivos Excel gerados receberão o sufixo _DRYRUN.

## Estrutura de Diretórios
Ao rodar o script, ele organizará os arquivos da seguinte forma:
1. raw_table.xlsx: A base de dados bruta baixada na execução atual.
2. filtered_comments.xlsx: A tabela apenas com os casos críticos (escalados pela IA).
3. archive/raw/: Pasta onde os backups das tabelas brutas anteriores são guardados com data e hora.
4. archive/filtered/: Pasta onde os backups das tabelas filtradas anteriores são guardados.
