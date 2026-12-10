# FGTS Calamidade – Cadastro de quem teve o saque negado

O cadastro é para moradores que tiveram o imóvel atingido no evento de 21/09/2026, não foram atendidos pela Defesa Civil na época e tiveram o saque do FGTS negado pela Caixa. A Defesa Civil verifica cada caso pelas provas enviadas e, se precisar, faz vistoria (registrada no M19). Quando o prejuízo é confirmado, o endereço entra na aba "Lista Caixa", que é a relação complementar de áreas afetadas, e o morador recebe a declaração.

O sistema tem três partes:

| Parte | Arquivo | Quem usa |
|---|---|---|
| Formulário do cidadão | `index.html` → `https://defesacivil-scs.github.io/fgts/` | Público (link aberto, sem chave) |
| Painel de análise | `fgts/painel.html?chave=…&op=…` | Servidores da Defesa Civil |
| Servidor (Apps Script) | `apps-script-fgts/fgts.gs` | Projeto Apps Script **próprio**, separado do M19 |

## Instalação (uma vez)

1. Em script.google.com, crie um **novo projeto** chamado `FGTS Calamidade`. Cole o conteúdo de `apps-script-fgts/fgts.gs`.
2. Execute `configurarFGTS` e autorize. A função cria no Meu Drive:
   - `FGTS_CALAMIDADE_2026/`
     - `00_Modelo`: modelo da declaração (não apagar)
     - `01_Pedidos`: um registro JSON por pedido
     - `02_Provas`: uma pasta por protocolo com fotos, vídeos, documentos, a assinatura e o **requerimento assinado (PDF)**
     - `03_Declaracoes_Emitidas`: PDFs das declarações deferidas
     - `04_Indeferidos`: as pastas de provas dos pedidos indeferidos vão para cá
     - `05_Lista_Caixa`: os arquivos CSV exportados para a Caixa
     - `99_Envios_em_andamento`: guarda os arquivos enquanto chegam; é limpa todos os dias
   - A planilha `FGTS Calamidade – Controle de Pedidos`, com as abas Pedidos, Áreas afetadas e Lista Caixa.
   - A **chave do painel**, que aparece no Registro de execução.
3. **Implantar → Nova implantação → App da Web.** Em "Executar como", escolha **Eu**; em "Quem pode acessar", escolha **Qualquer pessoa**. Copie a URL que termina em `/exec`.
4. Cole a URL em `URL_ENVIO`, nos dois arquivos `fgts/index.html` e `fgts/painel.html`, e publique no GitHub Pages.
5. Na aba **Áreas afetadas**, cole a relação de endereços enviada à Caixa (Anexo I): logradouro, bairro, nº inicial, nº final e CEP.
6. Para gerar os links pessoais do painel, use `python3 tools/gerar_links.py "https://…/m19-mobile/fgts/painel.html?chave=CHAVE" operadores.csv`.
7. Para ver os arquivos na rede, use a mesma cópia automática do M19: sincronize a pasta `FGTS_CALAMIDADE_2026` pelo Google Drive no PC da SEST e copie para `\\srv-dfs-01\SESMob\DefesaCivil\FGTS_CALAMIDADE`.

## Fluxo

1. **Cidadão:** preenche o cadastro, informa a negativa da Caixa, cola o link do Google Maps e anexa fotos, vídeos e documentos. Depois aceita a Declaração de Veracidade e Responsabilidade e assina com o dedo. Recebe um protocolo `FGTS-2026-0001`.
2. **Conferência automática:** o sistema procura o endereço no M19 (protocolo ou mesmo endereço) e na aba "Áreas afetadas".
3. **Avaliação técnica**, no painel: o avaliador responde, para cada informação do requerente, Concordo, Não concordo ou Não foi possível verificar.
   - As informações avaliadas são: residência, danos compatíveis com o evento, fotos e vídeos do imóvel, e localização.
   - Quando é preciso ir ao local, o avaliador marca **Visita técnica necessária**, e o pedido fica "Aguardando vistoria". Depois da visita, ele registra uma nova avaliação com data, resultado (prejuízo constatado ou não), equipe e protocolo M19.
   - O parecer pode ser favorável, desfavorável ou inconclusivo. Ficam registrados nome, cargo, matrícula, data e hora do avaliador.
4. **Ratificação**, no painel: o responsável confirma a decisão.
   - As decisões possíveis são deferir, pedir complemento, indeferir ou cancelar.
   - Ficam registrados nome, cargo, matrícula, data e hora de quem ratificou.
   - Só é possível deferir com uma avaliação favorável. O fundamento "visita técnica" exige uma visita com prejuízo constatado.
   - Ao deferir, o sistema gera a declaração em PDF, com avaliador, ratificador e visita, e inclui o endereço na aba "Lista Caixa", que é a relação complementar.
5. **Consulta do cidadão:** ele acompanha a situação pelo protocolo e pelo CPF, envia o complemento pedido e baixa a declaração.

Na planilha ficam as colunas "Parecer da avaliação", "Avaliado por", "Data da avaliação", "Itens da avaliação", "Visita técnica", "Ratificado por" e "Data da ratificação". O histórico completo fica no registro de cada pedido.

## Limites

- Vídeos: até 200 MB cada. Fotos e PDFs: até 20 MB cada. No máximo 30 arquivos por pedido. Os arquivos vão em partes de 4 MB direto para o Drive.
- E-mails automáticos: uma conta Gmail comum envia cerca de 100 e-mails por dia pelo Apps Script; uma conta Google Workspace envia cerca de 1.500. Se o volume passar disso, o pedido é registrado mesmo assim, só o e-mail deixa de sair.
- Um pedido em aberto por CPF.

## Textos a conferir antes de divulgar

Os textos ficam no início de `fgts.gs`:
- `FG.EVENTO`, `FG.DECRETO`, `FG.PORTARIA` e `FG.PRAZO`
- a lista `FG_DECLARACAO`, com a declaração de veracidade que aparece no formulário e no requerimento assinado
- o texto da declaração municipal, na função `fgEmitir_`
