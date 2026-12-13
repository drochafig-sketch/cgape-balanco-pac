# -*- coding: utf-8 -*-
"""Páginas, rodapé institucional, modais legais e gestor de cookies/armazenamento do CGAPE.

Atende às diretrizes de transparência ativa da LGPD no Poder Público (Lei nº 13.709/2018,
arts. 7º, III, 18, 23 a 30 e 41), Termos de Uso e Responsabilidade Funcional, esclarecimento
expresso de gratuidade institucional (ausência de cobrança/reembolso comercial) e controle
granular de cookies estritamente necessários vs. armazenamento funcional local (localStorage),
com acessibilidade WCAG 2.1 AA (landmarks, hierarquia de títulos, contraste >= 4.5:1 e foco
preso por teclado nos modais).

IMPORTANTE: os campos marcados com [PREENCHER: ...] / [CONFIRMAR: ...] abaixo devem ser
revisados e validados pela equipe institucional da Casa Civil / Assessoria Jurídica (PGE-BA).
"""
from __future__ import annotations

import html
import identidade_visual as iv
import relogio

# ---------------------------------------------------------------------------
# Placeholders institucionais editáveis (NÃO inventar CNPJ ou nome de DPO)
# ---------------------------------------------------------------------------
DADOS_INSTITUCIONAIS = {
    "orgao_controlador": (
        "Estado da Bahia — Casa Civil "
        "(Coordenação Geral de Acompanhamento de Políticas Estratégicas — CGAPE)"
    ),
    "sigla_curta": "Governo do Estado da Bahia · Casa Civil · CGAPE",
    "cnpj": "[PREENCHER: CNPJ oficial da Casa Civil do Estado da Bahia]",
    "endereco": (
        "3ª Avenida, Plataforma IV, nº 390 — Centro Administrativo da Bahia (CAB), "
        "Salvador/BA, CEP 41745-005 [CONFIRMAR ENDEREÇO OFICIAL]"
    ),
    "email_contato": "[PREENCHER: e-mail institucional da CGAPE / suporte técnico]",
    "telefone_contato": "[PREENCHER: telefone/ramal institucional da CGAPE]",
    "ouvidoria": (
        "Ouvidoria Geral do Estado da Bahia (OGE-BA) — "
        "https://www.ba.gov.br/ouvidoria | Central 0800 284 0011"
    ),
    "encarregado_nome": (
        "[PREENCHER: Nome completo e ato/portaria de designação do Encarregado (DPO) da Casa Civil/BA]"
    ),
    "encarregado_contato": (
        "[PREENCHER: E-mail institucional do Encarregado pelo Tratamento de Dados Pessoais (DPO)]"
    ),
    "retencao_auditoria": (
        "Registros operacionais de acesso e edições mantidos em trilha rotativa de até "
        "5.000 eventos ativos e pelo prazo legal de auditoria administrativa aplicável "
        "[VALIDAR PRAZO FINAL COM ASSESSORIA JURÍDICA / PGE-BA]."
    ),
    "foro": "Comarca de Salvador — Estado da Bahia",
}


def _esc(texto: str) -> str:
    return html.escape(str(texto or ""), quote=True)


def _conteudo_secoes_html() -> dict[str, str]:
    d = {k: _esc(v) for k, v in DADOS_INSTITUCIONAIS.items()}
    atualizado = relogio.agora_bahia().strftime("%d/%m/%Y")

    privacidade = f"""
    <section aria-labelledby="leg-tit-priv">
      <h2 id="leg-tit-priv">1. Política e Aviso de Privacidade Institucional (LGPD)</h2>
      <p class="cgape-leg-meta">Última atualização estrutural: {atualizado} · Base normativa: Lei Federal nº 13.709/2018 (LGPD — Capítulo IV, Tratamento de Dados Pessoais pelo Poder Público) e Lei nº 12.527/2011 (LAI).</p>

      <div class="cgape-leg-alerta" role="note">
        <strong>Nota de governança:</strong> os campos destacados entre colchetes (<code>[PREENCHER / CONFIRMAR]</code>) são espaços reservados para preenchimento oficial pela administração da Casa Civil e validação jurídica.
      </div>

      <h3>1.1. Identificação do Controlador e do Encarregado (DPO)</h3>
      <ul class="cgape-leg-lista">
        <li><strong>Controlador:</strong> {d["orgao_controlador"]}</li>
        <li><strong>CNPJ:</strong> {d["cnpj"]}</li>
        <li><strong>Endereço administrativo:</strong> {d["endereco"]}</li>
        <li><strong>Canal institucional de suporte:</strong> {d["email_contato"]} · {d["telefone_contato"]}</li>
        <li><strong>Encarregado pelo Tratamento de Dados Pessoais (DPO — art. 23, III e art. 41 da LGPD):</strong> {d["encarregado_nome"]} ({d["encarregado_contato"]})</li>
        <li><strong>Canal ao cidadão e ao titular:</strong> {d["ouvidoria"]}</li>
      </ul>

      <h3>1.2. Finalidade Pública e Base Legal do Tratamento</h3>
      <p>Este sistema tem finalidade estritamente pública e institucional: subsidiar o acompanhamento de empreendimentos do Novo PAC, ações prioritárias estaduais, prazos de pautas governamentais e atos oficiais publicados no Diário Oficial do Estado da Bahia (DOE). O tratamento de dados pessoais ocorre com fundamento no <strong>art. 7º, incisos II e III, c/c art. 23 da LGPD</strong> (cumprimento de obrigação legal/regulatória e execução de políticas públicas pela Administração Pública), bem como para prevenção à fraude e segurança da informação institucional.</p>

      <h3>1.3. Dados Pessoais Tratados (Princípio da Minimização — art. 6º, III)</h3>
      <ul class="cgape-leg-lista">
        <li><strong>Credenciais funcionais de usuários internos:</strong> identificador de login (ex.: <code>nome.sobrenome</code>), nome de exibição, cargo/coordenação opcional, perfil/permissões atribuídas e hash criptográfico da senha (derivado via <code>PBKDF2-HMAC-SHA256</code> com 600.000 iterações e sal aleatório individual — a senha em texto puro jamais é armazenada).</li>
        <li><strong>Registros de segurança e auditoria:</strong> data e hora (fuso <code>America/Bahia</code>), identificador do usuário autenticado, máquina/origem e tipo de operação realizada (login, falha de autenticação, gestão de contas e edições de registros administrativos).</li>
        <li><strong>Dados administrativos de acompanhamento:</strong> indicação funcional de responsável técnico/órgão em pautas administrativas e atos públicos oficiais extraídos do Diário Oficial do Estado (fonte pública oficial).</li>
      </ul>

      <h3>1.4. Compartilhamento e Serviços Externos</h3>
      <p>O sistema <strong>não comercializa dados</strong> nem integra scripts de publicidade, rastreadores comportamentais ou ferramentas externas de analytics. O envio de resumos por WhatsApp (<code>wa.me</code>) ou abertura de coordenadas no Google Maps ocorre <strong>exclusivamente sob acionamento manual e voluntário do usuário</strong>, mediante confirmação prévia antes de deixar o ambiente institucional.</p>

      <h3>1.5. Armazenamento, Segurança e Prazo de Retenção</h3>
      <p>{d["retencao_auditoria"]}</p>

      <h3>1.6. Direitos do Titular (art. 18 da LGPD)</h3>
      <p>Respeitadas as hipóteses legais aplicáveis ao Poder Público, o titular pode solicitar confirmação de tratamento, acesso, correção de dados incompletos ou inexatos e informações sobre uso compartilhado por meio do canal do Encarregado (DPO) ou da <strong>{d["ouvidoria"]}</strong>.</p>
    </section>
    """

    termos = f"""
    <section aria-labelledby="leg-tit-termos">
      <h2 id="leg-tit-termos">2. Termos de Uso, Responsabilidade Funcional e Gratuidade</h2>
      <p class="cgape-leg-meta">Aplicável aos modos Desktop (<code>.exe</code>) e Web institucional do painel CGAPE.</p>

      <h3>2.1. Regras de Uso e Guarda de Credenciais</h3>
      <ul class="cgape-leg-lista">
        <li>As credenciais de acesso são <strong>pessoais, funcionais e intransferíveis</strong>, sendo vedado o compartilhamento de senhas entre servidores ou terceiros.</li>
        <li>Toda operação realizada sob sessão autenticada (criação/edição de prazos, exportação de relatórios e administração de acessos) é registrada em trilha de auditoria nominal.</li>
        <li>Ao utilizar campos de texto livre (como <em>Observações</em>), o usuário compromete-se a registrar apenas informações técnicas pertinentes à ação pública, abstendo-se de inserir dados pessoais sensíveis (art. 5º, II, da LGPD) desnecessários.</li>
      </ul>

      <h3>2.2. Natureza Pública Gratuita (Inexistência de Cobrança, Planos ou Reembolso)</h3>
      <p>Esta aplicação constitui <strong>ferramenta governamental interna/institucional gratuita</strong> mantida pela {d["orgao_controlador"]}. <strong>Não há comercialização de produtos, licenças, assinaturas, checkout financeiro ou relação de consumo regida pelo Código de Defesa do Consumidor (CDC)</strong>, razão pela qual não se aplicam cobranças, trocas comerciais ou políticas de reembolso financeiro. Dúvidas ou solicitações de desativação de conta funcional devem ser encaminhadas a {d["email_contato"]} ou ao administrador do sistema.</p>

      <h3>2.3. Propriedade Intelectual e Uso das Informações</h3>
      <p>Os painéis, relatórios consolidados, códigos-fonte institucionais, brasões e marcas oficiais (Governo do Estado da Bahia e Novo PAC) destinam-se exclusivamente ao acompanhamento governamental e à transparência administrativa, observadas as normas de classificação da Lei de Acesso à Informação (Lei nº 12.527/2011) e a legislação eleitoral vigente.</p>

      <h3>2.4. Disponibilidade Técnica e Limitações</h3>
      <p>Os indicadores exibidos refletem o processamento das bases oficiais na data e hora de referência informadas em cada painel, cabendo às secretarias e órgãos executores a atualização primária dos dados setoriais.</p>

      <h3>2.5. Legislação Aplicável e Foro</h3>
      <p>Estes Termos regem-se pela legislação brasileira e pelas normas administrativas do Estado da Bahia, ficando eleito o foro da <strong>{d["foro"]}</strong> para dirimir eventuais controvérsias.</p>
    </section>
    """

    cookies = """
    <section aria-labelledby="leg-tit-cookies">
      <h2 id="leg-tit-cookies">3. Política de Cookies e Armazenamento Local</h2>
      <p class="cgape-leg-meta">Transparência sobre cookies HTTP e chaves de <code>localStorage</code> utilizadas no navegador.</p>

      <table class="cgape-leg-tabela">
        <thead>
          <tr>
            <th scope="col">Categoria</th>
            <th scope="col">Status</th>
            <th scope="col">Itens utilizados e finalidade</th>
          </tr>
        </thead>
        <tbody>
          <tr>
            <td><strong>Estritamente necessários</strong></td>
            <td><span class="cgape-leg-tag ok">Sempre ativo</span></td>
            <td>Cookie de sessão assinado (<code>session</code>, <code>HttpOnly</code>, <code>SameSite=Lax</code>) para manter o login ativo com segurança, mais a escolha registrada neste aviso (<code>cgapeConsentimentoStorageV1</code>).</td>
          </tr>
          <tr>
            <td><strong>Preferências funcionais locais</strong></td>
            <td><span class="cgape-leg-tag opt">Configurável</span></td>
            <td>Chaves locais no seu próprio navegador (<code>localStorage</code>) para lembrar tema claro/escuro (<code>cgapeTemaV2</code>), filtros selecionados e, somente se você marcar a caixa na tela de login, seu identificador de usuário (<code>cgapeUltimoUsuario</code>). Nenhum desses dados é enviado a terceiros.</td>
          </tr>
          <tr>
            <td><strong>Analytics / Desempenho de terceiros</strong></td>
            <td><span class="cgape-leg-tag off">Não utilizado</span></td>
            <td>Nenhum script de Google Analytics, Tag Manager, Hotjar ou Clarity está presente no sistema.</td>
          </tr>
          <tr>
            <td><strong>Marketing / Publicidade</strong></td>
            <td><span class="cgape-leg-tag off">Não utilizado</span></td>
            <td>Nenhum pixel publicitário (Meta Pixel, anúncios ou cookies entre sites) é carregado.</td>
          </tr>
        </tbody>
      </table>

      <div class="cgape-leg-box-pref">
        <label class="cgape-leg-switch">
          <input type="checkbox" id="cgapeChkPrefFuncional" checked>
          <span><strong>Permitir armazenamento local de preferências funcionais</strong> (tema visual, estado de filtros e opção voluntária de lembrar usuário)</span>
        </label>
        <div class="cgape-leg-acoes-pref">
          <button type="button" class="cgape-leg-btn cgape-leg-btn-prim" id="cgapeBtnSalvarPrefModal">Salvar Minha Escolha</button>
          <button type="button" class="cgape-leg-btn cgape-leg-btn-sec" id="cgapeBtnRejeitarModal">Apenas Estritamente Necessários (Limpar Locais)</button>
        </div>
        <p class="cgape-leg-status-pref" id="cgapeStatusPrefModal" role="status" aria-live="polite"></p>
      </div>
    </section>
    """
    return {"privacidade": privacidade, "termos": termos, "cookies": cookies}


CSS_COMPONENTE_LEGAL = f"""
.cgape-rodape-legal {{
  margin-top: auto;
  padding: 14px 24px 18px;
  border-top: 1px solid #C4CBD6;
  background: {iv.hex_css(iv.CINZA_CLARO)};
  color: {iv.hex_css(iv.NAVY)};
  font-family: {iv.FONTE_CSS};
  font-size: 12px;
  line-height: 1.5;
}}
.cgape-rodape-inner {{
  max-width: 1120px;
  margin: 0 auto;
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  justify-content: space-between;
  gap: 8px 18px;
}}
.cgape-rodape-orgao {{
  color: {iv.hex_css(iv.CINZA_TEXTO)};
}}
.cgape-rodape-links {{
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  gap: 6px 14px;
}}
.cgape-rodape-links a,
.cgape-rodape-links button {{
  background: none;
  border: none;
  padding: 2px 4px;
  font: inherit;
  font-weight: 700;
  color: {iv.hex_css(iv.AZUL)};
  text-decoration: underline;
  cursor: pointer;
  border-radius: 4px;
}}
.cgape-rodape-links a:hover,
.cgape-rodape-links button:hover {{
  color: {iv.hex_css(iv.NAVY)};
}}
.cgape-rodape-links a:focus-visible,
.cgape-rodape-links button:focus-visible {{
  outline: 2px solid {iv.hex_css(iv.AZUL)};
  outline-offset: 2px;
}}
html[data-tema="escuro"] .cgape-rodape-legal {{
  background: #0D1B30;
  border-top-color: #2A4365;
  color: #EAF0F7;
}}
html[data-tema="escuro"] .cgape-rodape-orgao {{
  color: #AEBBCD;
}}
html[data-tema="escuro"] .cgape-rodape-links a,
html[data-tema="escuro"] .cgape-rodape-links button {{
  color: #7DBBF3;
}}

/* Banner discreto de cookies / armazenamento local */
.cgape-cookie-banner {{
  position: fixed;
  left: 16px;
  right: 16px;
  bottom: 16px;
  max-width: 960px;
  margin: 0 auto;
  z-index: 9500;
  background: #FFFFFF;
  color: {iv.hex_css(iv.NAVY)};
  border: 2px solid {iv.hex_css(iv.NAVY)};
  border-radius: 12px;
  padding: 14px 18px;
  box-shadow: 0 12px 34px rgba(11, 31, 63, 0.28);
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  justify-content: space-between;
  gap: 12px 18px;
  font-family: {iv.FONTE_CSS};
  font-size: 12.8px;
  line-height: 1.45;
}}
.cgape-cookie-banner[hidden] {{ display: none !important; }}
.cgape-cookie-texto {{ flex: 1 1 420px; }}
.cgape-cookie-texto strong {{ color: {iv.hex_css(iv.NAVY)}; }}
.cgape-cookie-acoes {{
  display: flex;
  flex-wrap: wrap;
  gap: 8px;
  align-items: center;
}}
.cgape-leg-btn {{
  font-family: {iv.FONTE_CSS};
  font-size: 12.5px;
  font-weight: 700;
  padding: 8px 13px;
  border-radius: 8px;
  cursor: pointer;
  border: 1px solid transparent;
}}
.cgape-leg-btn:focus-visible {{
  outline: 2px solid {iv.hex_css(iv.AZUL)};
  outline-offset: 2px;
}}
.cgape-leg-btn-prim {{
  background: {iv.hex_css(iv.AZUL)};
  color: #FFFFFF;
}}
.cgape-leg-btn-prim:hover {{ background: #084785; }}
.cgape-leg-btn-sec {{
  background: #FFFFFF;
  color: {iv.hex_css(iv.NAVY)};
  border-color: #6E7889;
}}
.cgape-leg-btn-sec:hover {{
  border-color: {iv.hex_css(iv.AZUL)};
  color: {iv.hex_css(iv.AZUL)};
}}
html[data-tema="escuro"] .cgape-cookie-banner {{
  background: #13233B;
  color: #EAF0F7;
  border-color: #4A6382;
}}
html[data-tema="escuro"] .cgape-cookie-texto strong {{ color: #FFFFFF; }}
html[data-tema="escuro"] .cgape-leg-btn-sec {{
  background: #0A1628;
  color: #EAF0F7;
  border-color: #5A7599;
}}
html[data-tema="escuro"] .cgape-leg-btn-prim {{
  background: #1B5FAA;
  color: #FFFFFF;
}}

/* Modal acessível de Privacidade / Termos / Cookies */
.cgape-modal-legal-bg {{
  position: fixed;
  inset: 0;
  z-index: 9800;
  background: rgba(6, 15, 30, 0.72);
  display: flex;
  align-items: center;
  justify-content: center;
  padding: 20px;
}}
.cgape-modal-legal-bg[hidden] {{ display: none !important; }}
.cgape-modal-legal {{
  background: #FFFFFF;
  color: {iv.hex_css(iv.NAVY)};
  width: 860px;
  max-width: 100%;
  max-height: 88vh;
  border-radius: 14px;
  border: 1px solid #8A94A6;
  box-shadow: 0 22px 60px rgba(0, 0, 0, 0.42);
  display: flex;
  flex-direction: column;
  overflow: hidden;
  font-family: {iv.FONTE_CSS};
}}
.cgape-modal-legal-topo {{
  background: {iv.hex_css(iv.NAVY)};
  color: #FFFFFF;
  padding: 16px 22px;
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 12px;
}}
.cgape-modal-legal-topo h2 {{
  margin: 0;
  font-size: 17px;
  font-weight: 800;
}}
.cgape-modal-legal-fechar {{
  background: rgba(255, 255, 255, 0.14);
  color: #FFFFFF;
  border: 1px solid rgba(255, 255, 255, 0.4);
  border-radius: 8px;
  padding: 6px 12px;
  font: inherit;
  font-size: 12.5px;
  font-weight: 700;
  cursor: pointer;
}}
.cgape-modal-legal-fechar:hover {{ background: rgba(255, 255, 255, 0.24); }}
.cgape-modal-legal-fechar:focus-visible {{ outline: 2px solid #7DBBF3; outline-offset: 2px; }}
.cgape-modal-legal-abas {{
  display: flex;
  gap: 6px;
  padding: 10px 22px 0;
  background: {iv.hex_css(iv.CINZA_CLARO)};
  border-bottom: 1px solid #C4CBD6;
  flex-wrap: wrap;
}}
.cgape-modal-legal-aba {{
  background: transparent;
  border: 1px solid transparent;
  border-bottom: 3px solid transparent;
  padding: 9px 14px;
  font: inherit;
  font-size: 13px;
  font-weight: 700;
  color: {iv.hex_css(iv.CINZA_TEXTO)};
  cursor: pointer;
  border-radius: 8px 8px 0 0;
}}
.cgape-modal-legal-aba[aria-selected="true"] {{
  background: #FFFFFF;
  color: {iv.hex_css(iv.NAVY)};
  border-color: #C4CBD6;
  border-bottom-color: {iv.hex_css(iv.AZUL)};
}}
.cgape-modal-legal-aba:focus-visible {{
  outline: 2px solid {iv.hex_css(iv.AZUL)};
  outline-offset: -2px;
}}
.cgape-modal-legal-corpo {{
  padding: 20px 24px 24px;
  overflow-y: auto;
  font-size: 13.5px;
  line-height: 1.6;
}}
.cgape-modal-legal-corpo h2 {{ margin: 0 0 6px; font-size: 18px; color: {iv.hex_css(iv.NAVY)}; }}
.cgape-modal-legal-corpo h3 {{ margin: 18px 0 6px; font-size: 14.5px; color: {iv.hex_css(iv.AZUL)}; }}
.cgape-leg-meta {{ margin: 0 0 14px; font-size: 12px; color: {iv.hex_css(iv.CINZA_TEXTO)}; }}
.cgape-leg-alerta {{
  padding: 10px 14px;
  border-radius: 8px;
  background: #FFF8E6;
  border: 1px solid #A65E00;
  color: #4A2A00;
  font-size: 12.5px;
  margin-bottom: 14px;
}}
.cgape-leg-lista {{ margin: 6px 0 12px 18px; padding: 0; }}
.cgape-leg-lista li {{ margin-bottom: 6px; }}
.cgape-leg-tabela {{ width: 100%; border-collapse: collapse; margin: 10px 0 16px; font-size: 12.8px; }}
.cgape-leg-tabela th {{ background: {iv.hex_css(iv.NAVY)}; color: #FFFFFF; text-align: left; padding: 8px 10px; }}
.cgape-leg-tabela td {{ padding: 8px 10px; border-bottom: 1px solid #C4CBD6; vertical-align: top; }}
.cgape-leg-tag {{
  display: inline-block;
  padding: 2px 8px;
  border-radius: 999px;
  font-size: 11px;
  font-weight: 700;
  white-space: nowrap;
}}
.cgape-leg-tag.ok {{ background: #E6F4EA; color: #1B5E20; }}
.cgape-leg-tag.opt {{ background: #E3EEFA; color: #084785; }}
.cgape-leg-tag.off {{ background: #ECEFF4; color: #4A5568; }}
.cgape-leg-box-pref {{
  padding: 14px;
  border-radius: 10px;
  border: 1px solid #8A94A6;
  background: {iv.hex_css(iv.CINZA_CLARO)};
}}
.cgape-leg-switch {{ display: flex; align-items: flex-start; gap: 10px; cursor: pointer; margin-bottom: 12px; }}
.cgape-leg-switch input {{ margin-top: 3px; width: 16px; height: 16px; }}
.cgape-leg-acoes-pref {{ display: flex; flex-wrap: wrap; gap: 8px; }}
.cgape-leg-status-pref {{ margin: 8px 0 0; font-size: 12.5px; font-weight: 700; color: {iv.hex_css(iv.VERDE)}; min-height: 18px; }}

html[data-tema="escuro"] .cgape-modal-legal {{
  background: #13233B;
  color: #EAF0F7;
  border-color: #4A6382;
}}
html[data-tema="escuro"] .cgape-modal-legal-abas {{
  background: #0A1628;
  border-bottom-color: #2A4365;
}}
html[data-tema="escuro"] .cgape-modal-legal-aba {{ color: #AEBBCD; }}
html[data-tema="escuro"] .cgape-modal-legal-aba[aria-selected="true"] {{
  background: #13233B;
  color: #FFFFFF;
  border-color: #2A4365;
  border-bottom-color: #7DBBF3;
}}
html[data-tema="escuro"] .cgape-modal-legal-corpo h2 {{ color: #FFFFFF; }}
html[data-tema="escuro"] .cgape-modal-legal-corpo h3 {{ color: #7DBBF3; }}
html[data-tema="escuro"] .cgape-leg-meta {{ color: #AEBBCD; }}
html[data-tema="escuro"] .cgape-leg-alerta {{
  background: #2B1F09;
  border-color: #F59E0B;
  color: #FDE68A;
}}
html[data-tema="escuro"] .cgape-leg-tabela td {{ border-bottom-color: #2A4365; }}
html[data-tema="escuro"] .cgape-leg-box-pref {{
  background: #0A1628;
  border-color: #4A6382;
}}
html[data-tema="escuro"] .cgape-leg-status-pref {{ color: #6EE7B7; }}
"""


def bloco_rodape_e_modais_legais(modo_web: bool = False) -> str:
    """Retorna HTML + CSS + JS do rodapé institucional, banner de cookies e modal legal."""
    sec = _conteudo_secoes_html()
    sigla = _esc(DADOS_INSTITUCIONAIS["sigla_curta"])
    href_priv = 'href="/privacidade"' if modo_web else 'href="#privacidade"'
    href_termos = 'href="/termos"' if modo_web else 'href="#termos"'

    return f"""
<style>{CSS_COMPONENTE_LEGAL}</style>
<footer class="cgape-rodape-legal" role="contentinfo">
  <div class="cgape-rodape-inner">
    <span class="cgape-rodape-orgao">{sigla} · Sistema público institucional gratuito</span>
    <nav class="cgape-rodape-links" aria-label="Informações legais e privacidade">
      <a {href_priv} data-cgape-legal="privacidade">Política de Privacidade (LGPD)</a>
      <a {href_termos} data-cgape-legal="termos">Termos de Uso</a>
      <button type="button" data-cgape-legal="cookies">Cookies e Armazenamento</button>
    </nav>
  </div>
</footer>

<aside class="cgape-cookie-banner" id="cgapeCookieBanner" role="region" aria-label="Aviso sobre cookies e armazenamento local" hidden>
  <div class="cgape-cookie-texto">
    <strong>Privacidade e Cookies:</strong> este sistema governamental <strong>não utiliza cookies publicitários nem scripts de rastreamento</strong>. Usamos apenas 1 cookie estritamente necessário de sessão e armazenamento local opcional para preferências visuais.
  </div>
  <div class="cgape-cookie-acoes">
    <button type="button" class="cgape-leg-btn cgape-leg-btn-prim" id="cgapeCookieAceitar">Aceitar Funcionais</button>
    <button type="button" class="cgape-leg-btn cgape-leg-btn-sec" id="cgapeCookieNecessarios">Rejeitar Opcionais</button>
    <button type="button" class="cgape-leg-btn cgape-leg-btn-sec" data-cgape-legal="cookies">Configurar</button>
  </div>
</aside>

<div class="cgape-modal-legal-bg" id="cgapeModalLegalBg" hidden>
  <div class="cgape-modal-legal" id="cgapeModalLegal" role="dialog" aria-modal="true" aria-labelledby="cgapeModalLegalTit">
    <div class="cgape-modal-legal-topo">
      <h2 id="cgapeModalLegalTit">Transparência, Privacidade (LGPD) e Termos de Uso</h2>
      <button type="button" class="cgape-modal-legal-fechar" id="cgapeModalLegalFechar" aria-label="Fechar janela de informações legais">Fechar (Esc)</button>
    </div>
    <div class="cgape-modal-legal-abas" role="tablist" aria-label="Seções jurídicas e de privacidade">
      <button type="button" class="cgape-modal-legal-aba" role="tab" id="cgapeTabBtnPriv" aria-controls="cgapePainelPriv" aria-selected="true" data-aba="privacidade">Política de Privacidade</button>
      <button type="button" class="cgape-modal-legal-aba" role="tab" id="cgapeTabBtnTermos" aria-controls="cgapePainelTermos" aria-selected="false" tabindex="-1" data-aba="termos">Termos de Uso</button>
      <button type="button" class="cgape-modal-legal-aba" role="tab" id="cgapeTabBtnCookies" aria-controls="cgapePainelCookies" aria-selected="false" tabindex="-1" data-aba="cookies">Cookies e Armazenamento</button>
    </div>
    <div class="cgape-modal-legal-corpo">
      <div id="cgapePainelPriv" role="tabpanel" aria-labelledby="cgapeTabBtnPriv">{sec["privacidade"]}</div>
      <div id="cgapePainelTermos" role="tabpanel" aria-labelledby="cgapeTabBtnTermos" hidden>{sec["termos"]}</div>
      <div id="cgapePainelCookies" role="tabpanel" aria-labelledby="cgapeTabBtnCookies" hidden>{sec["cookies"]}</div>
    </div>
  </div>
</div>

<script>
(function () {{
  var CHAVE_CONSENT = "cgapeConsentimentoStorageV1";
  var CHAVES_OPCIONAIS = [
    "cgapeUltimoUsuario", "cgapeFormatoRelatorio", "cgapeBaseAtiva",
    "monStatusEntregue", "monRaFiltros", "prz-rel-zoom", "prz-rel-tema"
  ];
  var banner = document.getElementById("cgapeCookieBanner");
  var modalBg = document.getElementById("cgapeModalLegalBg");
  var modalEl = document.getElementById("cgapeModalLegal");
  var btnFechar = document.getElementById("cgapeModalLegalFechar");
  var chkPref = document.getElementById("cgapeChkPrefFuncional");
  var statusPref = document.getElementById("cgapeStatusPrefModal");
  var ultimoFoco = null;

  function lerConsentimento() {{
    try {{ return localStorage.getItem(CHAVE_CONSENT) || ""; }} catch (e) {{ return ""; }}
  }}
  window.cgapePodeSalvarPreferencia = function () {{
    return lerConsentimento() !== "necessarios";
  }};
  function limparOpcionais() {{
    try {{
      CHAVES_OPCIONAIS.forEach(function (k) {{ localStorage.removeItem(k); }});
    }} catch (e) {{}}
  }}
  function gravarConsentimento(valor) {{
    try {{ localStorage.setItem(CHAVE_CONSENT, valor); }} catch (e) {{}}
    if (valor === "necessarios") limparOpcionais();
    if (chkPref) chkPref.checked = (valor !== "necessarios");
    if (banner) banner.hidden = true;
  }}

  var atual = lerConsentimento();
  if (!atual && banner) {{
    banner.hidden = false;
  }} else if (chkPref) {{
    chkPref.checked = (atual !== "necessarios");
  }}

  var btnAceitar = document.getElementById("cgapeCookieAceitar");
  var btnNec = document.getElementById("cgapeCookieNecessarios");
  if (btnAceitar) btnAceitar.addEventListener("click", function () {{ gravarConsentimento("funcionais"); }});
  if (btnNec) btnNec.addEventListener("click", function () {{ gravarConsentimento("necessarios"); }});

  var btnSalvarModal = document.getElementById("cgapeBtnSalvarPrefModal");
  var btnRejModal = document.getElementById("cgapeBtnRejeitarModal");
  if (btnSalvarModal) {{
    btnSalvarModal.addEventListener("click", function () {{
      var modo = (chkPref && chkPref.checked) ? "funcionais" : "necessarios";
      gravarConsentimento(modo);
      if (statusPref) statusPref.textContent = modo === "funcionais"
        ? "Preferência salva: armazenamento funcional local permitido."
        : "Preferência salva: apenas o estritamente necessário está ativo.";
    }});
  }}
  if (btnRejModal) {{
    btnRejModal.addEventListener("click", function () {{
      gravarConsentimento("necessarios");
      if (statusPref) statusPref.textContent = "Dados opcionais locais removidos; apenas o cookie de sessão necessário permanece ativo.";
    }});
  }}

  var abasBtns = Array.prototype.slice.call(document.querySelectorAll(".cgape-modal-legal-aba"));
  var paineis = {{
    privacidade: document.getElementById("cgapePainelPriv"),
    termos: document.getElementById("cgapeTabBtnTermos") ? document.getElementById("cgapePainelTermos") : null,
    cookies: document.getElementById("cgapePainelCookies")
  }};

  function ativarAba(nome, focarAba) {{
    if (!paineis[nome]) nome = "privacidade";
    abasBtns.forEach(function (b) {{
      var ativa = b.getAttribute("data-aba") === nome;
      b.setAttribute("aria-selected", ativa ? "true" : "false");
      b.setAttribute("tabindex", ativa ? "0" : "-1");
      if (ativa && focarAba) b.focus();
    }});
    Object.keys(paineis).forEach(function (k) {{
      if (paineis[k]) paineis[k].hidden = (k !== nome);
    }});
    if (statusPref) statusPref.textContent = "";
  }}

  abasBtns.forEach(function (b, idx) {{
    b.addEventListener("click", function () {{ ativarAba(b.getAttribute("data-aba"), false); }});
    b.addEventListener("keydown", function (ev) {{
      if (ev.key === "ArrowRight" || ev.key === "ArrowLeft") {{
        ev.preventDefault();
        var prox = ev.key === "ArrowRight" ? (idx + 1) % abasBtns.length : (idx - 1 + abasBtns.length) % abasBtns.length;
        ativarAba(abasBtns[prox].getAttribute("data-aba"), true);
      }}
    }});
  }});

  window.cgapeAbrirLegal = function (aba) {{
    ultimoFoco = document.activeElement;
    ativarAba(aba || "privacidade", false);
    modalBg.hidden = false;
    btnFechar.focus();
  }};

  function fecharModal() {{
    if (modalBg.hidden) return;
    modalBg.hidden = true;
    if (ultimoFoco && typeof ultimoFoco.focus === "function") {{
      try {{ ultimoFoco.focus(); }} catch (e) {{}}
    }}
  }}

  btnFechar.addEventListener("click", fecharModal);
  modalBg.addEventListener("click", function (ev) {{
    if (ev.target === modalBg) fecharModal();
  }});

  document.querySelectorAll("[data-cgape-legal]").forEach(function (el) {{
    el.addEventListener("click", function (ev) {{
      if (ev.ctrlKey || ev.metaKey || ev.shiftKey || ev.button === 1) return;
      ev.preventDefault();
      window.cgapeAbrirLegal(el.getAttribute("data-cgape-legal"));
    }});
  }});

  document.addEventListener("keydown", function (ev) {{
    if (modalBg.hidden) return;
    if (ev.key === "Escape") {{
      ev.preventDefault();
      fecharModal();
      return;
    }}
    if (ev.key === "Tab") {{
      var focaveis = Array.prototype.slice.call(
        modalEl.querySelectorAll('button:not([disabled]), [href], input:not([disabled]), select:not([disabled]), textarea:not([disabled]), [tabindex]:not([tabindex="-1"])')
      ).filter(function (el) {{ return !el.closest("[hidden]") && el.offsetParent !== null; }});
      if (!focaveis.length) return;
      var pri = focaveis[0], ult = focaveis[focaveis.length - 1];
      if (ev.shiftKey && document.activeElement === pri) {{
        ev.preventDefault();
        ult.focus();
      }} else if (!ev.shiftKey && document.activeElement === ult) {{
        ev.preventDefault();
        pri.focus();
      }}
    }}
  }});
}})();
</script>
"""


def montar_pagina_legal_html(aba_inicial: str = "privacidade") -> str:
    """Página HTML completa e semântica para as rotas /privacidade, /termos e /reembolso."""
    sec = _conteudo_secoes_html()
    logo_governo = iv.data_uri_logo("GOVERNO.png")
    sigla = _esc(DADOS_INSTITUCIONAIS["sigla_curta"])
    titulos = {
        "privacidade": "Política de Privacidade (LGPD) — CGAPE",
        "termos": "Termos de Uso e Responsabilidade Funcional — CGAPE",
        "cookies": "Política de Cookies e Armazenamento Local — CGAPE",
    }
    aba = aba_inicial if aba_inicial in titulos else "privacidade"

    return f"""<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{titulos[aba]}</title>
<style>
{iv.CSS_TOKENS}
{CSS_COMPONENTE_LEGAL}
* {{ box-sizing: border-box; }}
body {{
  margin: 0;
  min-height: 100vh;
  display: flex;
  flex-direction: column;
  font-family: var(--ivp-fonte);
  background: var(--ivp-cinza-claro);
  color: var(--ivp-navy);
}}
.ivp-cabecalho {{ padding: 14px 40px; min-height: 92px; display: flex; flex-direction: column; justify-content: center; }}
.ivp-cabecalho h1.ivp-titulo {{ margin: 0; font-size: 28px; font-weight: 700; color: #FFFFFF; }}
.ivp-governo-logo {{ position: absolute; right: 32px; top: 50%; transform: translateY(-50%); height: 64px; width: auto; }}
.leg-barra-voltar {{
  max-width: 960px;
  width: 100%;
  margin: 18px auto 0;
  padding: 0 20px;
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 12px;
  flex-wrap: wrap;
}}
.leg-voltar {{
  display: inline-flex;
  align-items: center;
  gap: 6px;
  color: {iv.hex_css(iv.AZUL)};
  font-weight: 700;
  text-decoration: none;
  padding: 6px 12px;
  border-radius: 8px;
  border: 1px solid #8A94A6;
  background: #FFFFFF;
}}
.leg-voltar:hover {{ border-color: {iv.hex_css(iv.AZUL)}; }}
.leg-voltar:focus-visible {{ outline: 2px solid {iv.hex_css(iv.AZUL)}; outline-offset: 2px; }}
main.leg-conteudo {{
  max-width: 960px;
  width: 100%;
  margin: 14px auto 32px;
  padding: 0 20px;
  flex: 1;
}}
.leg-cartao {{
  background: #FFFFFF;
  border: 1px solid #8A94A6;
  border-radius: 14px;
  padding: 26px 30px;
  margin-bottom: 18px;
  box-shadow: var(--ivp-sombra-hover);
  line-height: 1.65;
  font-size: 14px;
}}
.leg-cartao h2 {{ margin-top: 0; color: {iv.hex_css(iv.NAVY)}; font-size: 20px; }}
.leg-cartao h3 {{ margin: 18px 0 6px; color: {iv.hex_css(iv.AZUL)}; font-size: 15px; }}
.leg-nav-secoes {{ display: flex; gap: 8px; flex-wrap: wrap; }}
.leg-nav-secoes a {{
  color: {iv.hex_css(iv.NAVY)};
  text-decoration: none;
  font-size: 13px;
  font-weight: 700;
  padding: 6px 12px;
  border-radius: 8px;
  background: #FFFFFF;
  border: 1px solid #8A94A6;
}}
.leg-nav-secoes a[aria-current="page"] {{
  background: {iv.hex_css(iv.AZUL)};
  color: #FFFFFF;
  border-color: {iv.hex_css(iv.AZUL)};
}}
html[data-tema="escuro"] body {{ background: #0A1628; color: #EAF0F7; }}
html[data-tema="escuro"] .leg-cartao {{ background: #13233B; border-color: #4A6382; }}
html[data-tema="escuro"] .leg-cartao h2 {{ color: #FFFFFF; }}
html[data-tema="escuro"] .leg-cartao h3 {{ color: #7DBBF3; }}
html[data-tema="escuro"] .leg-voltar,
html[data-tema="escuro"] .leg-nav-secoes a {{ background: #13233B; color: #EAF0F7; border-color: #4A6382; }}
html[data-tema="escuro"] .leg-nav-secoes a[aria-current="page"] {{ background: #1B5FAA; color: #FFFFFF; border-color: #7DBBF3; }}
</style>
<script>(function(){{var t="escuro";try{{t=localStorage.getItem("cgapeTemaV2")||"escuro";}}catch(e){{}}if(t==="escuro")document.documentElement.setAttribute("data-tema","escuro");}})();</script>
</head>
<body>
<header class="ivp-cabecalho">
  <h1 class="ivp-titulo">CGAPE — Informações Legais e Privacidade</h1>
  <div class="ivp-subtitulo">COORDENAÇÃO GERAL DE ACOMPANHAMENTO DE POLÍTICAS ESTRATÉGICAS</div>
  <img class="ivp-governo-logo" src="{logo_governo}" alt="Governo do Estado da Bahia">
</header>

<div class="leg-barra-voltar">
  <a class="leg-voltar" href="/">← Voltar ao Sistema</a>
  <nav class="leg-nav-secoes" aria-label="Navegação entre documentos legais">
    <a href="/privacidade" {'aria-current="page"' if aba == 'privacidade' else ''}>Política de Privacidade</a>
    <a href="/termos" {'aria-current="page"' if aba == 'termos' else ''}>Termos de Uso e Gratuidade</a>
    <a href="/privacidade#secao-cookies" {'aria-current="page"' if aba == 'cookies' else ''}>Cookies e Armazenamento</a>
  </nav>
</div>

<main class="leg-conteudo" id="conteudo-principal">
  <article class="leg-cartao" id="secao-privacidade">{sec["privacidade"]}</article>
  <article class="leg-cartao" id="secao-termos">{sec["termos"]}</article>
  <article class="leg-cartao" id="secao-cookies">{sec["cookies"]}</article>
</main>

<footer class="cgape-rodape-legal" role="contentinfo">
  <div class="cgape-rodape-inner">
    <span class="cgape-rodape-orgao">{sigla} · Sistema público institucional gratuito</span>
    <span>Atendimento ao titular: {_esc(DADOS_INSTITUCIONAIS["ouvidoria"])}</span>
  </div>
</footer>
<script>
(function () {{
  var CHAVE_CONSENT = "cgapeConsentimentoStorageV1";
  var chk = document.getElementById("cgapeChkPrefFuncional");
  var st = document.getElementById("cgapeStatusPrefModal");
  try {{ if (chk) chk.checked = (localStorage.getItem(CHAVE_CONSENT) !== "necessarios"); }} catch (e) {{}}
  var bSalvar = document.getElementById("cgapeBtnSalvarPrefModal");
  var bRej = document.getElementById("cgapeBtnRejeitarModal");
  if (bSalvar) bSalvar.addEventListener("click", function () {{
    var v = (chk && chk.checked) ? "funcionais" : "necessarios";
    try {{ localStorage.setItem(CHAVE_CONSENT, v); }} catch (e) {{}}
    if (st) st.textContent = "Preferência registrada com sucesso.";
  }});
  if (bRej) bRej.addEventListener("click", function () {{
    try {{
      localStorage.setItem(CHAVE_CONSENT, "necessarios");
      localStorage.removeItem("cgapeUltimoUsuario");
    }} catch (e) {{}}
    if (chk) chk.checked = false;
    if (st) st.textContent = "Dados opcionais removidos; apenas o estritamente necessário permanece ativo.";
  }});
}})();
</script>
</body>
</html>"""
