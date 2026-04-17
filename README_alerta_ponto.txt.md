# Alerta de batimento de ponto

Este pacote cria um alerta que abre quando você ligar o notebook e fizer login no Windows.

## O que ele faz
- abre automaticamente com o Windows
- mostra a hora de entrada
- cria um cronômetro até o horário de saída
- quando zera, começa a contar hora extra
- salva os registros em `registro_horas.xlsx`

## Arquivos
- `ponto_alerta.py` -> aplicativo principal
- `config_ponto.json` -> onde você ajusta a carga horária
- `registro_horas.xlsx` -> planilha gerada automaticamente
- `iniciar_ponto.bat` -> atalho simples para iniciar o app

## Antes de usar
Instale Python 3 no Windows.
Depois, no Prompt de Comando, rode:

```bash
pip install openpyxl
```

## Como configurar
Abra o arquivo `config_ponto.json`.

Exemplo:
- `08:00:00` = jornada de 8 horas
- `08:48:00` = jornada de 8 horas e 48 minutos

## Como iniciar manualmente
Dê duplo clique em `iniciar_ponto.bat`

## Como iniciar automaticamente com o Windows
1. Pressione `Win + R`
2. Digite `shell:startup`
3. Copie o arquivo `iniciar_ponto.bat` para essa pasta

Pronto. Da próxima vez que o Windows iniciar e você entrar na sua conta, o alerta abrirá sozinho.

## Como funciona a planilha
A planilha `registro_horas.xlsx` terá:
- Data
- Entrada
- Saída prevista
- Saída real
- Horas trabalhadas
- Hora extra
- Status

## Observações
- enquanto o app estiver aberto, ele atualiza a planilha
- quando você clicar em `Bater ponto de saída`, ele fecha e grava o horário final
- se você quiser deixar a janela menor ou mudar o título, edite o `config_ponto.json`
