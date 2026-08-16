# Painel OKRs · Hiperautomação

App local para cadastrar e acompanhar os OKRs da Release Train — cada KR
correlacionado a um time (ou a "Todos os times") — usando um arquivo Excel
como banco de dados compartilhado via OneDrive.

Feito só com **Python + Excel + HTML**: sem JavaScript próprio, sem `.bat`,
sem executável. Cada clique em "Salvar" recarrega a página com os dados já
atualizados — é o Flask que monta o HTML pronto a cada vez.

---

## 1. Setup inicial (uma pessoa faz isso, uma vez)

1. Instale o Python 3.10+ na máquina, se ainda não tiver:
   https://www.python.org/downloads/ (marque "Add python.exe to PATH").
2. Escolha uma pasta dentro do OneDrive que **todos os PMs já sincronizam**,
   por exemplo: `OneDrive - SuaEmpresa\Painel OKRs\`.
3. Copie a pasta inteira deste projeto para dentro dela.
4. Abra um terminal (cmd ou PowerShell) nessa pasta e instale as dependências:
   ```
   pip install -r requirements.txt
   ```
5. Abra `config.json` e ajuste o caminho do Excel para apontar para dentro
   dessa mesma pasta do OneDrive, por exemplo:
   ```json
   {
     "excel_path": "C:\\Users\\SEU_USUARIO\\OneDrive - SuaEmpresa\\Painel OKRs\\data\\okrs.xlsx"
   }
   ```
   **Importante:** todo PM precisa ter esse mesmo caminho configurado
   (trocando só `SEU_USUARIO` pelo Windows de cada um, já que o OneDrive usa
   o nome da conta na estrutura de pastas). O padrão (`./data/okrs.xlsx`)
   já funciona sozinho, contanto que a pasta do app inteira esteja dentro
   do OneDrive.

## 2. Como o modelo de dados funciona

- A **RT pode ter vários OKRs** no mesmo ciclo (não é mais um objetivo só).
- Cada KR pertence a um OKR da RT e, opcionalmente, a **um KR "pai"** — é
  assim que um KR de squad fica relacionado ao KR da RT que ele contribui
  para alcançar. Exemplo:
  ```
  OKR da RT — Inovações
    KR — Hardmoney 80MM                         (KR "de topo")
      KR — Squad XPTO: adquirir 50MM             (KR de squad, filho do de cima)
      KR — Squad XPTT: adquirir 40MM             (KR de squad, filho do de cima)
  ```
  Cada KR — de topo ou de squad — tem sua própria linha de base, meta e
  histórico de atualizações; o vínculo com o pai é só organizacional, não
  soma os números automaticamente (times diferentes podem medir em unidades
  diferentes, então quem decide como interpretar a soma é você).
- Todo KR pode ser associado a **um ou mais times**, ou a **"Todos os
  times"** quando não é responsabilidade de um squad específico (o próprio
  campo de seleção permite marcar vários times de uma vez, segurando Ctrl).
- Um KR de squad pode, mais tarde, ser "promovido" a KR de topo (ou
  vice-versa) — é só trocar o campo "KR pai" na edição dele.

## 3. Uso do dia a dia (cada PM)

1. Abra um terminal na pasta do projeto.
2. Rode:
   ```
   python app.py
   ```
3. Uma janela de terminal fica aberta rodando o app, e o navegador abre
   sozinho em `http://127.0.0.1:5177`.
4. Para parar, feche a janela do terminal (ou aperte Ctrl+C nela).

No canto inferior da barra lateral, o app mostra se está **conectado** ao
Excel e quem foi a **última pessoa que atualizou os dados** e quando.

> **Dica:** para não digitar o comando toda vez, qualquer pessoa pode criar
> um atalho do Windows manualmente (botão direito na Área de Trabalho →
> Novo → Atalho) apontando para `python.exe` com o argumento `app.py` e o
> "Iniciar em" configurado para a pasta do projeto. Isso é um recurso normal
> do Windows, não precisa de nenhum script adicional.

### Se aparecer "Sem conexão"

Normalmente significa que o arquivo Excel está aberto direto no Excel
Desktop (ele trava o arquivo para outros programas escreverem) ou que o
OneDrive está no meio de uma sincronização. Feche o Excel se estiver aberto
e espere alguns segundos, depois recarregue a página.

### Se aparecer "Os dados foram atualizados por outra pessoa"

Significa que alguém salvou algo enquanto você estava com a página aberta.
Recarregue a página (F5) e tente de novo — isso é intencional, para ninguém
sobrescrever o trabalho de outra pessoa sem perceber.

### Excluindo algo

Todo botão de excluir leva primeiro a uma página de confirmação, mostrando
exatamente o que será apagado (por exemplo, quantas atualizações ficam
órfãs). Só é excluído de verdade depois de confirmar nessa segunda tela.

## 4. Como a segurança dos dados funciona

- **Controle de versão**: cada gravação exige a versão que a página tinha em
  mãos. Se os dados mudaram por baixo, a gravação é recusada com um aviso —
  nunca sobrescreve silenciosamente.
- **Backup automático**: antes de cada gravação bem-sucedida, uma cópia do
  Excel anterior é salva em `data/backups/` (mantém as últimas 20). Se algo
  corromper, é só copiar o backup mais recente por cima de `data/okrs.xlsx`.
- **Log de alterações**: toda edição de meta, correção de valor e exclusão
  fica registrada na aba Histórico, com quem fez e quando (usa o usuário do
  Windows automaticamente, via `getpass.getuser()`).

### O que isso NÃO resolve

Essa arquitetura depende do OneDrive sincronizar os arquivos entre
computadores — e isso acontece de forma assíncrona (segundos a minutos de
atraso), não em tempo real. Se duas pessoas salvarem quase ao mesmo tempo em
computadores diferentes, ainda existe uma janela pequena de risco de conflito
de sincronização do próprio OneDrive (não do nosso app). As proteções acima
reduzem bastante o risco e garantem que nada se perde silenciosamente, mas
para uso simultâneo pesado e constante, seria necessário um banco de dados
de verdade com servidor central — trocado conscientemente por simplicidade.

## 5. Solução de problemas

| Sintoma | Causa provável | O que fazer |
|---|---|---|
| "python não é reconhecido..." | Python não está no PATH | Reinstale marcando "Add python.exe to PATH" |
| Nada abre no navegador | Firewall/antivírus bloqueou a porta 5177 | Libere `127.0.0.1:5177`, ou abra `http://127.0.0.1:5177` manualmente |
| "Sem conexão" | Excel aberto no Excel Desktop, ou OneDrive sincronizando | Feche o Excel; aguarde alguns segundos |
| "Os dados foram atualizados por outra pessoa" | Outra pessoa salvou antes de você | Recarregue a página (comportamento esperado) |
| Rodou `python app.py` de novo sem fechar o anterior | Já tem uma instância rodando | O app detecta isso e só abre o navegador de novo — normal |
| Dados sumiram/corromperam | Conflito raro de sincronização do OneDrive | Restaure o backup mais recente em `data/backups/` |

## 6. Estrutura do projeto

```
app.py                 Backend Flask — cada rota processa um formulário
                          e devolve HTML pronto, ou redireciona de volta
excel_store.py           Leitura/escrita do Excel, versionamento, backups
operations.py              Regras de negócio (criar/editar/excluir com cascata)
paths.py                     Resolve o caminho do config.json e do Excel
templates/               Páginas HTML (Jinja2) — zero JavaScript
  base.html                 Layout com a barra lateral e o status de conexão
  config.html                 OKRs da RT (vários por ciclo) / Times
  updates.html                  Registrar atualização
  history.html                    Histórico editável + log de alterações
  charts.html                       Gráficos (SVG gerado no servidor)
  confirm_delete.html               Tela de confirmação antes de excluir
  _cycle_bar.html, _kr_detail.html    Pedaços de HTML reutilizados
                                        (_kr_detail.html cuida da hierarquia
                                        KR de topo → KRs de squad e do
                                        seletor de vários times)
static/style.css        Visual (cores, fontes, componentes) — CSS puro
static/logo.png           Logo usada na sidebar e como ícone da aba
config.json               Caminho do Excel compartilhado
data/okrs.xlsx              O "banco de dados"
data/backups/                 Cópias de segurança automáticas
requirements.txt        Duas dependências: Flask e openpyxl
```
