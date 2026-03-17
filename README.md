📊 RPA - Automação de Relatório BPe + Tratamento de Dados

⚠️ Observação: Este script foi desenvolvido para um projeto real, aplicado em ambiente corporativo, com o objetivo de automatizar processos operacionais relacionados à extração e tratamento de dados fiscais (BPe).

🚀 Sobre o projeto

Este projeto automatiza todo o fluxo de coleta, processamento e consolidação de dados a partir de um sistema web e arquivos fiscais, eliminando tarefas manuais repetitivas.

A automação realiza desde o acesso ao sistema, download de relatórios, até o cruzamento e enriquecimento de dados, gerando um arquivo final pronto para análise.

⚙️ Funcionalidades

🔐 Login automatizado em sistema web (Selenium)

📅 Filtro de dados por período definido pelo usuário

📥 Download automático de relatório BPe (.xls)

📂 Monitoramento da pasta de Downloads

🔄 Renomeação e organização automática de arquivos

📄 Leitura de arquivo SPED Fiscal (.txt)

🔗 Cruzamento de dados entre SPED e relatório BPe

🧠 Tratamento e padronização de dados com Pandas

🗺️ Mapeamento de localidades (origem/destino) via base auxiliar

📊 Geração de relatório final consolidado em Excel

🛠️ Tecnologias utilizadas

Python

Selenium

Pandas

OpenPyXL

WebDriver Manager

🔄 Fluxo da automação
1. Usuário informa data inicial e final
2. Script acessa o sistema web
3. Realiza login automaticamente
4. Navega até o módulo de relatórios
5. Aplica filtros e gera relatório BPe
6. Realiza download do arquivo
7. Identifica e move o arquivo para o diretório do script
8. Processa o arquivo SPED Fiscal (.txt)
9. Realiza o merge entre os dados (SPED + BPe)
10. Enriquece com códigos de localidades
11. Gera o arquivo final consolidado (.xlsx)

📁 Estrutura esperada
📂 projeto/
│
├── script.py
├── SpedFiscal.txt
├── Localidades REGISTRO.xlsx
└── (RelatorioBPe.xls será gerado automaticamente)

▶️ Como executar

Instale as dependências:

pip install selenium pandas openpyxl webdriver-manager


Execute o script:

python script.py


Informe o período no formato:

dd/mm/aaaa

📊 Saída

O script gera automaticamente:

Nome_BPE FINAL.xlsx


Contendo:

Chave BPe

Data da venda

Origem e destino

Nome das localidades

Código de origem e destino

💡 Aplicação real

Este projeto foi desenvolvido para:

Reduzir tempo operacional

Evitar erros manuais

Padronizar relatórios

Automatizar processos repetitivos

📈 Resultados

⏱️ Processo que levava minutos/horas executado em poucos segundos

🔄 Automação completa (end-to-end)

📊 Dados consolidados prontos para análise

⚠️ Observações

O sistema web utilizado foi omitido por questões de segurança

Credenciais devem ser configuradas diretamente no script

Estrutura dos elementos (XPath) pode variar conforme o sistema
