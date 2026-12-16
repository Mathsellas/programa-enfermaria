# Programa da enfermaria: boletins SISREG, laboratório e imagem em PDF

Para cada paciente **PENDENTE** do censo (sem PSIQ e sem os que estão com "-"), o programa:

- salva o **boletim SISREG** atual como `NOME SOBRENOME SISREG.pdf`. O boletim **DEVOLVIDO** também é baixado, uma vez por dia, como `NOME SOBRENOME DEVOLVIDO SISREG.pdf`; quando ele volta a PENDENTE ou REENVIADA, o devolvido é apagado e entra o atualizado;
- busca no **Labor Clínico** e no **Lab. Municipal (ResultNET)** os **3 pedidos mais recentes** do paciente e salva cada laudo como `LAB dd-mm-aaaa nº do pedido.pdf`;
- busca na **Tomografia ICDM (Tzion)** e no **DIS (Animati)** todos os exames de imagem **da última semana** que já têm laudo.

Tudo fica numa **pasta por paciente** em `Documentos\Pacientes UPA\NOME COMPLETO` (ou na pasta que você escolher em **Mudar pasta**; ela nunca pode ficar na nuvem).

## Instalar pelo instalador (.exe), o jeito mais fácil

1. Baixe o instalador: https://github.com/Mathsellas/programa-enfermaria/releases/latest/download/Instalar-Programa-Enfermaria.exe
2. Dê dois cliques nele. Se o Windows mostrar "O Windows protegeu o computador", clique em **Mais informações > Executar assim mesmo** (o programa não tem certificado pago de assinatura).
3. Clique em **Instalar**. Uma janela preta mostra o andamento (Python, bibliotecas e navegador, uns 200 MB, de 5 a 10 minutos). Não feche essa janela.
4. No fim, clique em **Concluir**. O atalho **Enfermaria UPA** fica na área de trabalho e no menu Iniciar.

Não precisa de senha de administrador: o programa fica em `%LOCALAPPDATA%\Programa Enfermaria`. Para remover, use **Configurações > Aplicativos > Programa Enfermaria > Desinstalar** (a pasta com os PDFs dos pacientes não é apagada; apague você mesmo se não precisar mais).

## Instalar pelo .zip (outro jeito)

1. Baixe `boletins-sisreg.zip`, clique com o botão direito > **Extrair tudo** e guarde a pasta onde quiser, por exemplo em Documentos. Se já tinha a versão antiga, pode apagar a pasta antiga.
2. Dê dois cliques em **instalar.bat**.
   - Se o computador não tiver Python, ele instala e pede para você fechar e abrir o `instalar.bat` de novo.
   - Se o Windows mostrar "O Windows protegeu o computador", clique em **Mais informações > Executar assim mesmo**.
3. Espere aparecer "Pronto!". Ele cria o atalho **Enfermaria UPA** na área de trabalho.
4. Na primeira vez que abrir, o programa mostra o **termo de uso** (`TERMO-DE-USO.md`). Leia, marque "Li o termo de uso e concordo com ele" e clique em **Aceito**. Sem o aceite o programa não funciona: nem a janela, nem a rodada automática do meio-dia, nem os arquivos .bat (o .bat mostra o termo e pede para digitar ACEITO). Cada usuário do Windows aceita uma vez; se o termo mudar, ele pede o aceite de novo. Dá para reler a qualquer hora no botão **Termo de uso**.
5. Na primeira rodada, ele pede o **seu** usuário e a **sua** senha de cada sistema (SISREG, laboratórios e clínicas de imagem). Cada pessoa usa o próprio acesso.

## Usar (todo dia)

1. Atualize no SISREG os boletins que estiverem **DEVOLVIDOS**.
2. Abra a planilha do censo, aba **CENSO**, clique em qualquer célula e aperte **Ctrl+A** e depois **Ctrl+C**.
3. Dê dois cliques no atalho **Enfermaria UPA** (ou em `Abrir Programa Enfermaria.bat`, na pasta do programa). Abre uma janela.
4. A janela já lê o censo copiado e mostra quantos pendentes achou. Se copiou depois de abrir, clique em **Ler censo copiado**.
5. Clique em um dos botões:
   - **Baixar tudo**: boletins e exames;
   - **Só boletins SISREG**;
   - **Só exames (laboratório e imagem)**;
   - **Escolher pacientes...**: abre a lista do censo com uma caixinha por paciente (o nascimento aparece ao lado, para separar homônimos). Marque um ou vários e ele baixa boletim, laboratório e imagem só deles. Bom para quem acabou de chegar ou quando o laboratório acabou de liberar algo. Esse modo nunca apaga pasta de ninguém.
6. Na primeira vez abre uma caixinha pedindo usuário e senha de cada sistema. Com **Guardar neste computador** marcado, a senha fica no **Gerenciador de Credenciais do Windows**, só neste computador. **Pular este sistema** deixa aquele site de fora naquele dia.
7. A barra mostra em qual paciente ele está, e o quadro mostra o que foi salvo (verde), o que precisa de atenção (laranja) e o que falhou (vermelho). No fim aparece **O QUE MUDOU HOJE** e depois o resumo.
8. Se houver exame com mais de 5 dias, abre uma caixinha com a lista para você marcar quais quer baixar.
9. **Abrir pasta dos pacientes** abre a pasta com os PDFs. **Trocar senha** serve para quando mudar a senha de algum sistema.

O navegador trabalha escondido. Os sites são consultados **ao mesmo tempo** (SISREG, os dois laboratórios e os dois sites de imagem, cada um no seu navegador), e cada linha do quadro mostra o nome do paciente na frente. Pode continuar usando o computador, só não feche a janela até aparecer "Pronto".

Os arquivos `baixar-tudo.bat`, `baixar-boletins.bat`, `baixar-exames.bat` e `trocar-senha.bat` continuam funcionando, no modo antigo de tela preta, caso a janela dê algum problema.

## Roda sozinho todo dia às 12:00

O `instalar.bat` deixa o programa marcado para rodar sozinho **todo dia às 12:00**. Nessa hora a janela abre minimizada na barra de tarefas, baixa tudo e fica lá com o resumo ("Enfermaria UPA: pronto às 12:xx").

- O computador precisa estar **ligado e com o seu usuário do Windows aberto** (pode estar bloqueado).
- As senhas precisam estar **guardadas**: rode uma vez pela janela com "Guardar neste computador" marcado.
- Ao meio-dia ninguém copia o censo, então ele usa o **último censo lido** pela janela (se for de até 36 horas antes). Se você copiou o censo antes do meio-dia, ele usa esse.
- Na execução automática ele não pergunta nada: exame com mais de 5 dias fica listado para você escolher na próxima vez que rodar pela janela.
- Para ligar ou desligar, use a caixinha **Rodar sozinho todo dia às 12:00**, embaixo na janela.
- Se você estiver rodando pela janela na hora, a execução do meio-dia não começa outra por cima.
- Quando termina, aparece um **aviso do Windows** no canto da tela com os números (boletins, laudos, novidades e falhas). O aviso não mostra nome de paciente, porque pode aparecer com a tela bloqueada.

## O que mudou hoje

No fim de cada rodada, antes do resumo, aparece a lista **O QUE MUDOU HOJE**, por paciente e com a hora:

- paciente que **entrou** na lista de pendentes;
- boletim que **mudou de situação** no SISREG (por exemplo, de PENDENTE para DEVOLVIDA);
- **resultado novo** ou **mais exames liberados** no laboratório;
- exame de imagem que **ganhou laudo**.

A lista junta todas as rodadas do dia (fica em `Pacientes UPA\_novidades.json`, que recomeça a cada dia).

## Pode rodar várias vezes no mesmo dia

O programa lembra o que já fez (em `Pacientes UPA\_controle.json`):

- **Boletim SISREG:** se o boletim do paciente já foi baixado hoje, ele nem pesquisa de novo. No dia seguinte baixa o atual e troca o de ontem. O **DEVOLVIDO** é baixado uma vez por dia (com DEVOLVIDO no nome), mas é pesquisado a cada execução: assim que você atualizar no SISREG e ele sair de DEVOLVIDO, o arquivo devolvido é apagado e o boletim novo é salvo. NÃO ENCONTRADO é pesquisado de novo a cada execução.
- **Laboratório:** ele procura a lista de pedidos (é o único jeito de ver se saiu pedido novo), mas **não baixa de novo** pedido que já baixou. A exceção é pedido com resultado parcial: no **Labor Clínico** ele lê, na tela do pedido, quantos exames estão "Liberado" e quantos "Aguardando"; no **Lab. Municipal**, o status "Resultados parciais". Quando sai exame novo, ele baixa a versão nova e troca a anterior. Enquanto nada muda, não baixa. No resumo aparece, por exemplo, "1 de 3 liberados".
- **Exame com mais de 5 dias que você disse que não quer:** não pergunta de novo.
- **Imagem:** exame já baixado não é baixado de novo. Os que estavam sem laudo são conferidos de novo.
- Quando não há nada novo para um paciente, aparece "nada novo" e ele segue para o próximo.

Nunca fica arquivo repetido: cada pasta tem **um só boletim SISREG** e cada exame tem um arquivo só. A troca só acontece depois que o arquivo novo chegou inteiro. Se um PDF estiver aberto em outro programa, o programa avisa para fechar e rodar de novo.

## Pacote da atualização diária (CRUE)

Paciente com boletim **DEVOLVIDO** não ganha pacote (e o pacote de outro dia é apagado), para não mandar boletim devolvido à CRUE. O pacote volta quando o boletim for atualizado no SISREG.

Para cada paciente com o **boletim de hoje** baixado, ele monta um PDF único `NOME SOBRENOME ATUALIZACAO dd-mm-aaaa.pdf` na pasta do paciente, com:

1. o boletim SISREG de hoje;
2. os laudos de laboratório da pasta (mais novo primeiro);
3. os exames de imagem da pasta (mais novo primeiro).

O PDF tem marcadores com o nome de cada documento. Fica um pacote só por pasta, refeito a cada execução e trocado no dia seguinte. É só anexar na resposta ao e-mail de solicitação de vaga. O programa **não envia** nada: o envio continua com você.

## Regras dos exames (os dois laboratórios)

O programa procura em **Labor Clínico** e no **Lab. Municipal (ResultNET)** e junta tudo. Os **3 pedidos mais recentes** valem somando os dois laboratórios:

- pedido com **até 5 dias**: baixa sozinho, uma vez (veja acima quando ele baixa de novo);
- pedido com **mais de 5 dias**: não baixa. No fim abre uma caixinha e você marca quais quer baixar (ou clica em Nenhum);
- pedido ainda **sem resultado**: aparece no resumo como "SEM RESULTADO AINDA".

Para não pegar exame de **homônimo**, ele confere a **data de nascimento do censo**:

- **Labor Clínico:** entra como Convênio, passa pelo aviso da LGPD, filtra pelo primeiro nome (e pelo nome completo se vierem pedidos demais) e compara a data de nascimento que aparece no cartão.
- **Lab. Municipal:** pesquisa os últimos 30 dias, digita o primeiro nome na "Pesquisa refinada", abre o laudo pela impressora e compara a data de nascimento mostrada no topo do laudo antes de salvar. O PDF é pego por onde o site mandar (dentro da janela, aba nova, botão de imprimir/baixar da janela ou da linha). Se o site só mostrar o laudo escrito na janela, sem PDF, o programa salva a impressão dessa janela.

A pasta fica só com os laudos dos **3 pedidos mais recentes**: quando sai pedido novo, o laudo do pedido mais antigo sai da pasta (só depois que os 3 mais recentes já têm laudo salvo). A busca junta todas as páginas da lista do laboratório, e no Lab. Municipal pesquisa pelo nome completo e pelo primeiro nome.

Os arquivos ficam como `LAB dd-mm-aaaa nº do pedido.pdf` (no Lab. Municipal o número é o do atendimento, tipo `MA-2026-...`).

## Regras dos exames de imagem (Tzion e DIS)

- Salva **todos** os exames (TC, USG, RM) da **última semana** que já têm laudo. Os que já foram baixados em outro dia não são baixados de novo.
- **Tzion:** marca "Semana", digita o primeiro nome e clica em Buscar. Se não achar nada, olha a lista inteira da semana, para pegar erro no primeiro nome. Exame sem "Laudado" marcado aparece no resumo como "IMAGEM SEM LAUDO". Com laudo, ele clica na impressora e salva o PDF como `TC dd-mm-aaaa ID.pdf`.
- **DIS:** digita o primeiro nome em Paciente/ID e clica em Buscar exames. Se não achar nada, tenta pelo último sobrenome. Com "Baixar laudo" na linha, salva como `RM dd-mm-aaaa hhmm DIS.pdf` (ou TC, USG). Sem "Baixar laudo", o exame ainda aguarda laudo e aparece no resumo.
- **Homônimos:** essas listas não mostram a data de nascimento, só a idade. Por isso ele confere se a idade bate com a data de nascimento do censo.

## Limpeza das pastas

Quando um paciente está há **2 dias fora da lista de pendentes**, a pasta dele é **apagada de vez** (não vai para a Lixeira). Exemplo: visto pela última vez na segunda, a pasta é apagada na rodada de quarta. Se ele voltar para a lista, os documentos são baixados de novo. A contagem fica em `Pacientes UPA\_controle.json`.

As **imagens de erro** em `Pacientes UPA\_erros` com mais de **7 dias** também são apagadas sozinhas.

## Pasta dos pacientes fora da nuvem (LGPD)

Os PDFs dos pacientes devem ficar **só neste computador**. Toda vez que abre, o programa confere se a pasta dos pacientes está dentro do **OneDrive, Google Drive, Dropbox, iCloud** ou numa **pasta de rede**. Se estiver, ele **não baixa nada** e oferece mover tudo para uma pasta segura (`C:\Users\seu-usuário\Pacientes UPA`, que o OneDrive não copia) ou para outra pasta que você escolher. A rodada do meio-dia e os arquivos .bat também se recusam a rodar nesse caso.

- Para mudar a pasta a qualquer hora, clique em **Mudar pasta**, no canto de baixo da janela.
- Depois de tirar a pasta do OneDrive (ou de outro serviço), entre no site dele e **esvazie a lixeira**: os arquivos apagados ficam lá por algumas semanas.
- O programa não consegue ver backups que copiam o disco inteiro. Se o computador tiver um, combine com a TI.

## Atualizar o programa (sem baixar tudo de novo)

As versões novas ficam no repositório `Mathsellas/programa-enfermaria` do GitHub (só o código, nenhum dado de paciente). Quem recebe o programa não precisa configurar nada: ele já procura as versões novas lá.

- **Repositório público:** funciona sem chave. **Repositório privado:** só atualiza sozinho quem tiver a chave só de leitura (**Atualizar programa > Configurar GitHub**); os outros atualizam pelo arquivo .zip.
- **Toda vez que você abrir o programa**, ele procura versão nova no GitHub e **se atualiza sozinho**, sem perguntar: a janela fecha e abre de novo já na versão nova (a versão aparece no topo). Se estiver sem internet, ele tenta de novo sozinho de tempos em tempos e atualiza assim que conectar. Se a versão nova chegar no meio de uma rodada, ele espera a rodada terminar, instala e a versão nova vale na próxima vez que abrir (a janela não fecha, para você ler o resumo). Também dá para conferir na hora em **Atualizar programa > Procurar versão nova**.
- **Execução do meio-dia:** se houver versão nova, ela se atualiza sozinha antes de rodar.
- **Sem internet ou sem GitHub:** **Atualizar programa > Usar arquivo .zip** e escolha o zip baixado.
- Cada arquivo baixado é conferido antes da troca. Se algo vier incompleto, nada é trocado. A versão anterior fica guardada em `_versao_anterior`, na pasta do programa.
- **A chave venceu:** crie outra no GitHub e coloque em **Configurar GitHub**.

A versão instalada aparece no canto de cima da janela.

## Se algo der errado

- **Mudou alguma senha:** na janela, clique em **Trocar senha** e escolha o sistema.
- **Algum paciente FALHOU:** em `Pacientes UPA\_erros` ficam imagens da tela na hora da falha e um `_diagnostico.txt` (este só com nomes de menu e endereços, sem dados de paciente). Olhe e **apague as imagens depois**, porque elas têm dados de paciente (de qualquer jeito, elas são apagadas sozinhas depois de 7 dias).
- **"O programa já está rodando" sem nada aberto:** a partir da versão 2026.12.04 isso se resolve sozinho (a marca de uma janela fechada no meio, ou de antes de reiniciar o computador, não vale). Em versão antiga, apague `Pacientes UPA\_rodando.trava`.
- **A execução do meio-dia não rodou:** confira se a caixinha "Rodar sozinho todo dia às 12:00" está marcada e se o computador estava com o seu usuário aberto. Se ela não deixar marcar, rode o `instalar.bat` de novo.
- **"Não achei pacientes":** faltou copiar o censo (passo 2). Também dá pra escrever um `lista.txt` na pasta do programa, uma linha por paciente: `NÚMERO NOME DO PACIENTE DD/MM/AAAA`.

## Sobre os dados (LGPD)

- Tudo roda no seu computador. Nada vai para outro lugar além dos próprios sistemas (SISREG, laboratórios e sites de imagem).
- As senhas ficam no cofre de senhas do Windows, da sua conta de usuário, e não em arquivo.
- O último censo lido fica em `Pacientes UPA\_censo.json` (só nome, número SISREG e nascimento dos pendentes), junto das pastas dos pacientes, para a execução do meio-dia. Ele é trocado a cada leitura.
- Use num computador com usuário do Windows só seu.
