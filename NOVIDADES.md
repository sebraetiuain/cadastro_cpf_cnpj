# Novidades

## 1.5.1
- Planilhas em lista: cada uma mostra o que está acontecendo (quantos registros, quantos já feitos, na fila, rodando, concluída) e tem um × para tirar da lista. Tirar uma que está rodando para só ela, salvando o que já foi feito; as outras continuam.
- "+ Adicionar" funciona com a automação rodando: a planilha nova entra na fila e começa numa aba nova, sem mexer nas que estão rodando.
- Corrigido: adicionar uma planilha da mesma pasta fazia a anterior começar do zero (o resultado dela mudava de nome). Agora ela continua do resultado que já tinha.
- Atualização mais resistente a redes de empresa: não usa mais a API do GitHub (que tem limite de consultas por endereço de internet), confere cada arquivo baixado e, no Windows, tenta de novo pelo proxy do próprio Windows. Se não houver conexão, o programa abre a versão instalada normalmente, e o detalhe do erro fica em erro_atualizacao.txt.

## 1.5.0
- Várias planilhas na mesma automação: em "Escolher" selecione mais de um arquivo (Ctrl ou Shift), ou use "+ Adicionar" para juntar arquivos de outras pastas. Cada planilha roda na sua própria aba do Chrome do bot, numerada: "[Consulta 1]", "[Consulta 2]"...
- Até 3 abas ao mesmo tempo por automação (ajuste em Opções > Execução); as outras esperam na fila e começam sozinhas.
- Progresso e contadores somam todas as planilhas; o registro mostra [1], [2]... na frente de cada linha.
- Cada planilha tem o seu resultado. Se duas planilhas estão na mesma pasta, o resultado leva o nome dela: "Log_Final - nome da planilha.xlsx".
- Parar e salvar para todas; ao continuar, cada uma segue de onde parou e as que já terminaram ficam como estão.

## 1.4.0
- Dá para rodar mais de uma automação ao mesmo tempo (Consulta, Cadastrar responsável e Atualizar PCD), cada uma com sua planilha.
- Cada automação trabalha na sua própria aba do Chrome do bot, marcada com o nome e a cor dela: título "[Consulta]", "[Responsável]" ou "[PCD]", ícone colorido, borda e um selo no canto da página. A aba fecha sozinha quando a automação termina.
- No menu do programa, as automações que estão rodando aparecem em verde com ●.
- Ao fechar o programa, todas param salvando o que já foi feito.

## 1.3.1
- Cadastrar responsável: se o relacionamento falhar (por exemplo, CPF recém-cadastrado que ainda não aparece na busca de contatos), o bot espera, recarrega a página do CNPJ e tenta de novo. Padrão: 2 tentativas com 15 s de espera (o dobro quando o CPF acabou de ser cadastrado); ajuste em Opções > Cadastro de responsável.
- Quando der certo só na 2ª tentativa, isso fica anotado em Observações.

## 1.3.0
- Nova tela **Cadastrar responsável**: planilha com CPF (responsável) e CNPJ (empresa) na mesma linha. Pesquisa os dois, cadastra quem só está na base CPE e relaciona o CPF como Representante no CNPJ.
- "Relacionamento já existente" conta como concluído.
- Baixada e Suspensa (no CPF ou no CNPJ) e CPF com "Óbito" na situação: não entra e não relaciona.
- Resultado em Log_Responsavel.xlsx, com a situação e o que aconteceu com o CPF, o CNPJ e o relacionamento, a etapa que deu problema e a mensagem do FOCO.
- Opção: marcar como Sim as autorizações de contato vazias no cadastro novo.

## 1.2.1
- Opção nova em Opções > Execução: "Ao continuar uma planilha, refazer os registros que deram erro". Desligada, quem deu erro fica como está e o bot segue só com o que falta (vale para a consulta e para o PCD).
- Ao continuar, a pergunta mostra quantos registros com erro serão refeitos ou mantidos.

## 1.2.0
- Nova tela **Atualizar PCD**: lê uma planilha com CPF, PCD (SIM/NÃO) e Tipo, pesquisa cada CPF no FOCO e ajusta "Pessoa com deficiência" e "Deficiência" (Física/Motora, Visual, Auditiva, Transtorno do Espectro Autista (TEA), Intelectual). Vários tipos: separe por ponto e vírgula.
- Só salva quando muda algo: quem já está correto não é editado. Cadastro só na base CPE não é criado.
- Resultado em Log_PCD.xlsx com o antes e o depois de cada pessoa, e a aba "Para conferir".
- Planilha modelo com listas para PCD e Tipo (botão Modelo).
- Opção: deixar os tipos iguais aos da planilha (tira os que não estão nela) ou só acrescentar.

## 1.1.0
- Nova tela **Gravar passos**: anota tudo o que você faz no Chrome do bot (cliques, o que digita ou escolhe, Enter/Tab/Esc, páginas abertas) e guarda os campos, botões, estrutura e foto de cada tela. Gera um .zip para montar o próximo script.
- Senhas nunca são gravadas. Por padrão, CPF, CNPJ, telefone e e-mail viram marcadores como [CNPJ, só números].
- Botões para pausar, guardar a tela atual e escrever anotações durante a gravação.

## 1.0.0
- Abre por atalho, sem precisar de Python instalado: o Python vem na pasta (pacote_python) e é preparado sozinho na primeira vez.
- Atualização pelo GitHub (botão em Versões ou sozinho ao abrir), com volta para a versão anterior.
- Tela nova: progresso, tempo restante e contadores de Baixadas, Suspensas, Acessados, Não encontrados e Erros.
- Opções: quais situações não entram no cadastro, pesquisar só CPF ou só CNPJ, refazer "Não encontrado", rede lenta, quantas falhas seguidas param o bot, abrir o resultado e tocar aviso ao terminar, tema claro/escuro.
- Resultado com cores e as abas Resultado, Baixadas e Suspensas, e Resumo.
- Continua de onde parou (também a partir do Log_Final.xlsx das versões anteriores).
- Aceita planilha .csv além de .xlsx.
- Ajuda: mapear a tela do FOCO, criar atalho, abrir pastas de erros e de configuração.
