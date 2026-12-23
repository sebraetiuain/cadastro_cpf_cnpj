# Consulta CPF/CNPJ - FOCO

Pesquisa cada CPF/CNPJ de uma planilha no FOCO (Salesforce), lê a **Situação Cadastral**
e entra no cadastro, menos nas situações escolhidas (por padrão **Baixada** e **Suspensa**,
que só são anotadas). Não preenche nem salva nada no cadastro.

## Instalar (sem Python)

1. Em **Code > Download ZIP**, baixe o projeto e extraia em uma pasta sua (por exemplo, Documentos).
   Não use uma pasta de rede nem a pasta Downloads do navegador sem extrair.
2. Dê dois cliques em **Criar atalho na Area de Trabalho.vbs**.
3. Abra pelo atalho **Consulta CPF-CNPJ**. Na primeira vez, uma janela prepara o Python que vem
   na pasta (`pacote_python`), sem internet e sem permissão de administrador. Leva cerca de 1 minuto.

Precisa do **Google Chrome** instalado.

## Usar

1. **Abrir Chrome** e fazer o login no FOCO.
2. **Escolher planilha**: colunas `CPF` e/ou `CNPJ` (ou `CPF/CNPJ`) na primeira linha. As outras
   colunas são ignoradas. Zeros à esquerda são completados. Aceita `.xlsx`, `.xlsm` e `.csv`.
3. **Iniciar**. Em cada linha, o CPF é pesquisado antes do CNPJ.

**Parar e salvar** termina o registro atual e para. Para continuar, escolha a mesma planilha
(sem mudar a ordem das linhas): o botão vira **Continuar**. Registros com erro são refeitos, a não
ser que você desligue "refazer os registros que deram erro" em **Opções**.

## Várias planilhas na mesma automação

Em **Escolher**, selecione mais de um arquivo (Ctrl ou Shift); **+ Adicionar** junta arquivos de outras
pastas. Cada planilha roda na sua aba do Chrome do bot, numerada (`[Consulta 1]`, `[Consulta 2]`...), até
3 ao mesmo tempo (**Opções > Execução**); as outras esperam na fila. O progresso soma todas e o registro
mostra `[1]`, `[2]`... Cada planilha tem o seu resultado; se duas estão na mesma pasta, o arquivo leva o
nome da planilha (`Log_Final - norte.xlsx`). Para continuar, escolha as mesmas planilhas: cada uma segue
de onde parou e as que já terminaram ficam como estão.

## Várias automações ao mesmo tempo

Consulta, Cadastrar responsável e Atualizar PCD podem rodar juntas, cada uma com sua planilha.
Cada uma usa a própria aba do Chrome do bot, marcada com o nome e a cor dela (título `[Consulta]`,
`[Responsável]` ou `[PCD]`, ícone, borda e selo no canto). Não use essas abas enquanto rodam; para
trabalhar no FOCO, abra outra aba. A aba fecha sozinha no fim. No menu, o que está rodando aparece
em verde. Gravar passos e Mapear a tela continuam exigindo que nenhuma automação esteja rodando.

Na mesma automação, a lista de planilhas mostra a situação de cada uma. **+ Adicionar** funciona
também com tudo rodando: a planilha nova entra na fila e ganha uma aba. O **×** tira uma planilha da
lista; se ela estiver rodando, só ela para, e o que foi feito fica salvo.

## Resultado

`Log_Final.xlsx`, na pasta da planilha, salvo a cada registro:

| Aba | Conteúdo |
| --- | --- |
| Resultado | Linha, CPF/CNPJ, Tipo, Origem, Situação Cadastral, Baixada?, Acessou?, Status (com cores) |
| Baixadas e Suspensas | Só essas situações |
| Resumo | Totais |

Erros geram uma foto e a lista de campos da tela em `erros_consulta`, ao lado da planilha.

## Cadastrar responsável (Representante)

Planilha com `CPF` (responsável) e `CNPJ` (empresa) na mesma linha; `Telefone` é opcional
(**Modelo** salva uma pronta). Para cada linha:

1. **CPF**: pesquisa. Situação com "Óbito", Baixada ou Suspensa: para aqui. Se abrir o formulário
   CPE (pessoa ainda sem cadastro no FOCO), completa só o que está vazio (Raça/Cor "Não informado",
   telefone da planilha, autorizações de contato e endereço pelo CEP) e salva. Depois pesquisa de novo
   para confirmar o cadastro.
2. **CNPJ**: o mesmo (Baixada e Suspensa param).
3. **Relacionamento**, na conta do CNPJ: Contatos Relacionados > Adicionar Relacionamento > Contato =
   CPF > Contato Principal = Não > papel Representante > Salvar. "Relacionamento já existente" conta
   como concluído. Se falhar (um CPF recém-cadastrado pode demorar a aparecer na busca de contatos),
   espera, recarrega a página e tenta de novo: 2 tentativas com 15 s por padrão, o dobro quando o CPF
   acabou de ser cadastrado (ajuste em **Opções**). Recusa do FOCO ao salvar não é repetida.

Cadastros que já existem no FOCO não são alterados. Resultado em `Log_Responsavel.xlsx`, com a situação
e o que aconteceu com o CPF, o CNPJ e o relacionamento, a **etapa com problema** e a **mensagem do FOCO**.

## Atualizar PCD

Na tela **Atualizar PCD**, escolha uma planilha com as colunas `CPF`, `PCD` (Sim, Não, Não Informado ou Prefiro não informar) e `Tipo`
(o botão **Modelo** salva uma pronta, com listas). O tipo é escrito como no FOCO: Física/Motora,
Visual, Auditiva, Transtorno do Espectro Autista (TEA) ou Intelectual; vários tipos separados por `;`.

Para cada CPF: pesquisa, abre o cadastro, clica no lápis de "Pessoa com deficiência", escolhe a opção da planilha,
passa os tipos para "Escolhidos" em "Deficiência" (um por vez) se a opção for Sim e salva. O tipo é obrigatório somente para Sim. Por padrão, os
tipos ficam iguais aos da planilha (em **Opções** dá para só acrescentar).

- Quem já está correto não é editado ("Já estava correto").
- Pessoa só na base CPE (sem cadastro no FOCO) não é criada.
- Linhas com CPF inválido, PCD vazio ou tipo não reconhecido não são tocadas.
- Se o FOCO recusar o salvamento, a mensagem dele vai para o resultado e a edição é cancelada.

Resultado em `Log_PCD.xlsx`, na pasta da planilha, com "Antes no FOCO" e "Depois no FOCO".
Também continua de onde parou.

## Gravar passos (para um novo script)

Na tela **Gravar passos**, clique em **Começar a gravar** e faça a tarefa uma vez no Chrome do bot,
com um registro de exemplo. São anotados os cliques, o que você digita ou escolhe, as teclas
Enter/Tab/Esc e as páginas abertas. A cada tela nova ficam guardados os campos e botões visíveis
(com uma sugestão de como localizar cada um), a estrutura da página e uma foto.

- **Anotar**: explique o passo com suas palavras (ex.: "aqui escolho a linha do CNPJ da planilha").
- **Guardar esta tela**: guarda a tela atual, por exemplo quando abre uma janela.
- **Parar e salvar**: gera `passos.md`, `passos.json`, a pasta `paginas` e um `.zip` em
  `%APPDATA%\ConsultaCPFCNPJ\gravacoes`.

Senhas nunca são gravadas. Com **Esconder CPF, CNPJ, telefone e e-mail** (ligado por padrão), esses
dados viram marcadores. Nomes de clientes e as fotos não são escondidos: confira antes de enviar.

## Opções

Situações que não entram no cadastro, pesquisar só CPF ou só CNPJ, refazer os "Não encontrado"
ao continuar, rede lenta (espera o dobro), quantas falhas seguidas param o bot, fechar as abas do
FOCO, abrir o resultado e tocar um aviso ao terminar, tema claro ou escuro.

## Atualização

O programa compara a versão instalada com a deste repositório (ao abrir ou em **Versões >
Procurar atualização**) e baixa só os arquivos do programa. Cada atualização guarda a versão
anterior, e dá para voltar em **Versões**. Se uma versão nova não abrir, a anterior volta sozinha.

Para publicar uma versão:

1. Suba `__version__` em `consulta/__init__.py` e anote em `NOVIDADES.md`.
2. `git add -A && python ferramentas/gerar_manifesto.py && git add MANIFESTO.txt`
3. Faça o push na `main` (opcional: crie a tag `v1.2.3` para ela aparecer na lista de versões).

O `MANIFESTO.txt` lista os arquivos e a soma de conferência de cada um. Com ele, a atualização usa
só `raw.githubusercontent.com` (sem a API do GitHub, que tem limite de 60 consultas por hora por
endereço de internet, e numa empresa várias máquinas saem pelo mesmo endereço). Se o Python não
conseguir conexão, no Windows o programa tenta pelo PowerShell, que usa o proxy configurado no
Windows. Sem conexão, abre a versão instalada; o detalhe fica em
`%APPDATA%\ConsultaCPFCNPJ\erro_atualizacao.txt`.

Se mudar o `requirements.txt`, o programa instala as bibliotecas novas no Python da pasta
(precisa de internet). Para trocar o próprio Python, rode `ferramentas/montar_pacote_python.sh`
e mude `pacote_python/versao.txt`: os computadores preparam o Python de novo na próxima abertura,
mas só recebem o pacote novo baixando o projeto de novo.

## Arquivos

| Arquivo | Papel |
| --- | --- |
| `Abrir Consulta CPF-CNPJ.vbs` | Abre o programa (prepara o Python na primeira vez) |
| `Criar atalho na Area de Trabalho.vbs` | Cria o atalho |
| `preparar.bat` | Junta e extrai o `pacote_python` em `runtime` |
| `iniciar.py` | Atualização, proteção contra versão com defeito e abertura |
| `consulta/foco.py` | Passos no FOCO com Playwright e tempos de espera |
| `consulta/execucao.py` | Leitura, consulta, salvamento e continuação |
| `consulta/interface/app.py` | Janela |
| `consulta/atualizador.py` | Atualização pelo GitHub |
| `consulta/gravador.py` | Gravação de passos e telas |
| `consulta/pcd.py` | Atualização de PCD |
| `consulta/responsavel.py` | Cadastro do responsável e relacionamento |

Para desenvolver sem o pacote: `pip install -r requirements.txt` e `python iniciar.py --sem-atualizar`.
