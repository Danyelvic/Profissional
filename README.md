# Controle de Bombas do Condomínio

Aplicativo local em Python com CustomTkinter para registrar eventos e gerar relatórios de funcionamento das bombas do condomínio onde trabalho como controlador de acesso.

## O que ele faz
- Lê a planilha de controle das bombas (Excel, via openpyxl)
- Calcula tempo de funcionamento por turno (diurno 07h–19h e noturno 19h–07h)
- Gera relatório em texto pronto para conferir e enviar manualmente pelo WhatsApp
- Diagnostica o horário do Windows (serviço W32Time) e compara com referência externa
- Salva histórico das ações da sessão

## Como usar
1. Instale as dependências: `pip install customtkinter openpyxl`
2. Ajuste os caminhos no início do arquivo `control_bombas.py` para a sua planilha
3. Execute: `python control_bombas.py`

Uso IA como ferramenta de estudo e apoio no desenvolvimento, revisando e entendendo o código que coloco nos meus projetos.
