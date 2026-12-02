# Agenda própria da Bob do Corte: como ligar

O site agenda pelo próprio `index.html` (página principal). Cada agendamento vira uma linha numa Planilha Google da barbearia, o barbeiro escolhido recebe um e-mail na hora (com cópia para a barbearia) e, todo dia às 7h, cada barbeiro recebe a lista dos cortes do dia. Se o cliente deixar o e-mail, ele recebe um lembrete 1 hora antes do horário (a coluna *Lembrete enviado* da planilha mostra quando foi).

Sempre que atualizar o código, rode **instalar** de novo: ele recria os gatilhos do resumo das 7h e dos lembretes. Para ver como ficam os e-mails, rode **testarEmail** ou **testarLembrete**: os dois mandam um exemplo só para o e-mail da barbearia.

Leva uns 10 minutos, uma vez só. Use a conta Google da barbearia.

## 1. Criar a planilha
1. Abra https://sheets.new (cria uma planilha nova).
2. Dê o nome **Agenda Bob do Corte**.

## 2. Colar o código
1. Na planilha: menu **Extensões > Apps Script**.
2. Apague o que estiver lá e cole todo o conteúdo do arquivo `Code.gs` desta pasta.
3. No topo do código, em `CONFIG`, troque os e-mails de exemplo pelos e-mails reais da barbearia, do Bob, do Ewerton e do Joab.
4. Clique no disquete (**Salvar**).

## 3. Rodar a instalação
1. Na barra de cima, escolha a função **instalar** e clique em **Executar**.
2. O Google pede permissão: **Revisar permissões**, escolha a conta, **Avançado > Acessar Agenda Bob do Corte (não seguro)** e **Permitir**. O aviso aparece porque o script é seu e não passou por revisão do Google; ele só mexe nesta planilha e manda e-mails pela sua conta.
3. Volte à planilha: apareceu a aba **Agendamentos**.

## 4. Publicar como App da Web
1. No Apps Script: **Implantar > Nova implantação**.
2. Na engrenagem, escolha **App da Web**.
3. *Executar como*: **Eu**. *Quem pode acessar*: **Qualquer pessoa**.
4. **Implantar** e copie a **URL do app da Web** (termina em `/exec`).

## 5. Ligar no site
Mande essa URL para o Claude, ou edite o `index.html` da raiz no GitHub, procure `const API=''` e cole a URL entre as aspas: `const API='https://script.google.com/macros/s/.../exec';`. Salve com **Commit changes**.

## No dia a dia
- **Ver a agenda:** abra a planilha (no celular, pelo app Google Planilhas). Filtre pela coluna *Data*.
- **Cancelar:** mude o *Status* para **Cancelado**. O horário volta a ficar livre no site.
- **Bloquear um horário** (folga, almoço maior): adicione uma linha à mão com Data (`2026-12-24`), Hora (`14:00`), Duração em minutos e o Barbeiro, e Status **Confirmado**.
- **Mudou preço, serviço ou horário de funcionamento?** Mude no site (`groups` e `hours` no `index.html`) e no `Code.gs` (`SERVICOS` e `HORARIOS`), para os dois baterem.
- **Mudou o código?** Em **Implantar > Gerenciar implantações**, edite a implantação e escolha **Nova versão**. A URL continua a mesma.

## Limites
- O Google envia até 100 e-mails por dia numa conta Gmail comum, mais que suficiente para uma barbearia.
- Esta agenda não conversa com o AppBarber. Se usarem os dois ao mesmo tempo, um horário pode ser marcado nos dois lugares.
