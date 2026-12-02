# MCP ACQUA — medições de campo e agente de relatórios

Estado em 01/12/2026 (São Paulo): serviço implantado no Render, ainda em homologação.
Endpoint MCP: https://acqua-mcp.onrender.com/mcp. A conexão personalizada
ACQUA GESTÃO — Medições foi autenticada no ChatGPT, que reconheceu as cinco ferramentas.
A credencial Google foi inserida pelo usuário no Render. Há uma planilha
exclusiva de homologação, criada vazia com apenas um cadastro fictício e
compartilhada com a conta dedicada. A escrita está habilitada somente para
essa base fictícia. A primeira consulta retornou HTTP 403 `SERVICE_DISABLED`:
é necessário ativar Google Sheets API no projeto da conta de serviço.
Nenhuma medição, fictícia ou real, foi gravada. O Streamlit funciona de forma
independente deste serviço.

## Fluxo e ferramentas

1. Thyago envia áudio/texto/foto de leitura. O agente transcreve valores legíveis,
   resolve cliente pelo ID cadastrado, piscina exata e data real em São Paulo.
   Confirmar origem RT explicitamente; nunca inferir só pelo nome do coletor.
2. `listar_condominios` retorna clientes ACQUA/ambas ativos e suas piscinas.
3. `preparar_medicao` valida sem gravar. Ausências ficam vazias; zero é leitura.
   Cloro total inferior ao livre é preservado e sinalizado, CC não vira zero.
4. `registrar_medicao` exige escopo `acqua:write` e habilitação de escrita.
   Escreve visita na aba existente `🔬 Visitas` e relê antes de confirmar.
   O identificador `V-MCP-<UUID>` é aceito pelo leitor do app (`startswith('V')`).
5. `consultar_operacao` reconcilia timeout usando o MESMO UUID.
6. `exportar_medicoes_mes` fornece medições e proveniência ao agente de relatórios,
   separado por cliente e competência. A primeira versão exporta somente registros
   deste MCP, com integridade verificável. Registros anteriores são apontados para
   conferência, nunca ignorados silenciosamente. Não há geração/envio de e-mail
   pelo servidor; o agente usa o renderizador já aprovado e pede OK do lote.

O MCP recebe dados estruturados/transcrição; ele não faz reconhecimento de áudio.
A interpretação ocorre na conversa. Não precisa contratar API de transcrição.
Não armazena o áudio original: preservar separadamente quando necessário.

## Hospedagem autorizada e implantada

- Render web service: US$ 7/mês (plano básico 512 MB).
- Disco persistente de 1 GB: US$ 0,25/mês.
- Autenticação: Auth0 Free, sujeita aos recursos/limites do plano.
- Estimativa de infraestrutura: US$ 7,25/mês, antes de câmbio, impostos,
  tráfego excedente e mudanças de preços. Conferir o total na contratação.
- Não pressupõe assinatura adicional de API OpenAI. A disponibilidade da conexão
  MCP personalizada no plano/ambiente ChatGPT deve ser verificada antes de gastar.
- Conta Render e Auth0 devem pertencer ao usuário. Não cadastrar cartão,
  contratar serviços ou criar assinatura sem aprovação específica.

Fontes oficiais consultadas: https://render.com/pricing,
https://render.com/docs/disks, https://auth0.com/pricing,
https://developers.openai.com/plugins/build/auth.

## Configuração do serviço

Usar Blueprint `integrations/acqua_mcp/render.yaml` apontando para a branch
revisada; Dockerfile na mesma pasta, contexto raiz. Começa com escrita desativada.
Uma única réplica/processo. O disco impede coexistência de réplicas durante deploys
no Render; o lock de arquivo serializa gravações entre processos. Não substituir
por disco efêmero nem escalar horizontalmente sem implementar lock distribuído.

Variáveis obrigatórias (somente no painel de secrets do host):

| Variável | Valor |
|---|---|
| ACQUA_SHEETS_ID | Primeiro a planilha fictícia exclusiva de homologação |
| ACQUA_GOOGLE_CREDENTIALS_JSON | JSON de conta de serviço dedicada, compartilhada apenas com a planilha pretendida |
| ACQUA_RT_NOME | Nome do responsável técnico autenticado |
| ACQUA_MCP_RESOURCE | URL HTTPS pública exata, incluindo `/mcp`; no Render, pode ser omitida para usar `RENDER_EXTERNAL_URL` + `/mcp` |
| ACQUA_OAUTH_ISSUER | Emissor OAuth HTTPS com barra final, conforme metadata |
| ACQUA_OAUTH_JWKS_URL | URL JWKS HTTPS do mesmo domínio do emissor |
| ACQUA_OAUTH_ALLOWED_SUBJECTS | `sub` do usuário autorizado; separados por vírgula, sem espaços extras |
| ACQUA_MCP_LOCK_FILE | `/var/data/acqua/writer.lock` no disco persistente |
| ACQUA_MCP_WRITE_ENABLED | `false` inicialmente; `true` após configurar homologação |
| PORT | Fornecida pelo host |

Não reutilizar PIN, secrets do Streamlit nem credencial administrativa genérica.
A conta de serviço dedicada tem o escopo Sheets e acesso somente à planilha
compartilhada com ela; não precisa de Drive ou Gmail. Configurar uma planilha
fictícia com as mesmas abas/colunas e piscinas antes de ligar a escrita real.
O serviço não cria abas, altera cadastros ou sobrescreve rascunhos.

### OAuth e conexão ChatGPT

Configurar provedor OAuth 2.1 com discovery e PKCE S256, emissão RS256 e audience
igual a `ACQUA_MCP_RESOURCE`. Criar scopes `acqua:read` e `acqua:write`.
Permitir somente o usuário responsável (allowlist do `sub`, também verificada no
servidor). Configurar cliente OAuth para a conexão ChatGPT, URI de redirecionamento
mostrada pelo próprio fluxo, com renovação via `offline_access` se disponível.
O provedor deve suportar o parâmetro RFC 8707 `resource` durante autorização e
troca de token; verificar no tenant real. Não assumir que apenas configurar
`audience` resolve interoperabilidade. O código valida audience exata e rejeita
usuário/emissor/assinatura/token expirado ou escopo insuficiente.

O SDK publica `/.well-known/oauth-protected-resource/mcp` e o challenge 401.
Conectar a URL `/mcp` por OAuth no ChatGPT depois da homologação. Não marcar a
conexão como ativa antes de listar ferramentas e executar uma operação fictícia
com gravação e releitura. O projeto não inclui um servidor emissor OAuth próprio.
Se os recursos OAuth necessários não estiverem disponíveis no plano gratuito,
reavaliar provedor/custo com o usuário antes de contratar outro plano.

## Homologação antes de ativar dados reais

- `/health`, 401 anônimo e metadata OAuth.
- Login, scopes e usuário correto; negar conta diferente.
- Listagem de Alfa/Adulto/Infantil na planilha fictícia.
- Áudio/transcrição → preparar → registrar → consultar → exportar competência.
- Reenvio do mesmo UUID não cria outra visita; conteúdo diferente é bloqueado.
- Conferir pH/CL/CT e complementares, inclusive zeros e ausências por piscina.
- Abrir o app de homologação e importar as visitas numa quarta-feira, sem deslocar
  datas. Adulto e Infantil podem chegar em mensagens separadas no mesmo dia.
- Usar o agente para gerar e conferir PDF integral; e-mail permanece sem envio.
- Reiniciar host e repetir consulta/mesmo UUID; só então configurar produção.

## Limites operacionais desta versão

Gravações são aditivas. Correção de piscina já registrada na mesma data é
bloqueada e exige conferência, sem sobrescrever dados. Não inclui foto documental,
assinatura, checklist, dosagem nem parecer inventado. Essas informações continuam
no fluxo do agente/app. O limite semanal do mensal foi preservado por piscina,
com data real de qualquer dia; o restante do histórico continua na origem.
Outros processos que editam a mesma planilha não participam do lock MCP; não
editar as linhas MCP manualmente enquanto uma operação estiver em andamento.

O envio de medições aqui não inicia execução contínua fora da conversa: cada
mensagem aciona uma operação. O agendamento mensal é independente do servidor.

## Verificação local

Instalar dependências MCP num ambiente separado da produção:

```bash
python -m pip install -r integrations/acqua_mcp/requirements.txt pytest
python -m pytest tests/mcp -q
python -m py_compile app.py integrations/acqua_mcp/*.py utils/rt_selecao_semanal.py
```

Os testes usam dados fictícios, SDK MCP HTTP real e planilha em memória; não são
homologação contra Google Sheets ou OAuth hospedados.

### Inicialização durante a configuração

O serviço inicia health e OAuth sem abrir a planilha. O adaptador Google só é
inicializado ao executar uma ferramenta autenticada; uma credencial ausente
continua sendo erro, nunca resposta de cadastro vazio. Isso permite homologar
a infraestrutura antes de fornecer credenciais Google. A allowlist de usuários
OAuth continua obrigatória: enquanto o usuário RT não for identificado, usar
apenas o marcador `pendente-homologacao`, que não corresponde a um usuário
real do provedor; a escrita permanece desativada. Nenhuma ferramenta deve ser
considerada pronta para uso real por mera resposta de `/health`.

### Verificação da infraestrutura hospedada

- Serviço Render `acqua-mcp`: implantação Live da branch `feat/mcp-medicoes-rt`.
- `/health`: HTTP 200, `status: ok`.
- `/mcp` sem autenticação: HTTP 401 com challenge OAuth.
- `/.well-known/oauth-protected-resource/mcp`: HTTP 200, recurso correto e emissor Auth0.
- Discovery do emissor: endpoints HTTPS e PKCE S256 anunciados.
- API Auth0 exclusiva para o endpoint MCP, acesso máquina-a-máquina desativado.
- Cliente público Native com PKCE, callback exato do ChatGPT, concessões de
  código e renovação; fluxo implícito desativado; escopos finitos de consulta
  e registro. Renovação com rotação, validade máxima de 30 dias.
- Identificação do login Google testada com sucesso; allowlist do servidor
  configurada para o responsável, sem expor identificador pessoal neste documento.
- Consentimento OAuth concluído: consulta, registro, perfil/e-mail e renovação
  autorizados pelo usuário. Cadastro autenticado: `plugin_asdk_app_6b0f803919188191a3c44f1ded6ed34f`.
  A interface listou `registrar_medicao` e as quatro ferramentas de leitura.
  O cadastro anterior `plugin_asdk_app_6b0f7c951c9881919f02be4f1c1378da` ficou
  sem ferramentas após falha inicial e não deve ser usado para medições.
- A rejeição inicial veio do marcador provisório na allowlist. O identificador
  real foi salvo no Render e a implantação corretiva ficou Live.
- Diagnóstico de rejeições registra apenas códigos/tipos locais de falha,
  sem tokens, claims nem mensagens de exceção. Suíte MCP: 40 testes aprovados.
- Credencial Google dedicada inserida pelo usuário e implantação Live.
- Planilha fictícia exclusiva criada do zero e compartilhada somente com a
  conta dedicada e seu proprietário. Esquema de Clientes A:P e Visitas A:Z
  conferido. Não se copiou a base privada de produção.
- Diagnóstico Google: `PermissionError`, HTTP 403, `SERVICE_DISABLED`.
  Ativar Google Sheets API antes de repetir a consulta. Erros de origem
  recebem mensagem explícita de indisponibilidade, nunca lista vazia.
- Suíte MCP após esse ajuste: 41 testes aprovados.
- Pendente: ativação da API Google Sheets no projeto da credencial,
  homologação de escrita/releitura/importação/PDF,
  depois habilitação dos dados reais. Health sozinho não comprova essas etapas.
