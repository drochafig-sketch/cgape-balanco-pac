"""Cruzamento do DOE com as bases (doe_cruzamento.py) — 29/12/2026."""
import unittest

import doe_cruzamento as dc


def diario(*atos, data="2026-12-10", suplemento=False):
    return {"data": data, "suplemento": suplemento, "licitacoes": [
        dict({"secretaria": "Secretaria da Saúde (SESAB)", "tipo": "", "sei": "—", "objeto": "",
              "empresa": "—", "valor": "—", "data": "—"}, **a) for a in atos]}


class TesteRegras(unittest.TestCase):
    def test_sei_igual_e_confirmado(self):
        a = dc.acao("Monitoramento", "SESAB-1", "Hospital X", "Ilhéus", "SESAB", seis=["019.5043.2021.0080775-10"])
        r = dc.cruzar([diario({"tipo": "RESUMO DE CONTRATO", "sei": "019.5043.2021.0080775-10"})], [a])
        self.assertEqual(len(r), 1)
        self.assertEqual(r[0]["nivel"], dc.CONFIRMADO)
        self.assertIn("019.5043.2021.0080775-10", r[0]["motivo"])

    def test_sei_citado_no_texto_da_acao(self):
        a = dc.acao("Controle de Prazos", 5, "Aprovação do projeto",
                    textos=["Processo SEI: 024.2049.2026.0005504-28"])
        r = dc.cruzar([diario({"objeto": "Processo 024.2049.2026.0005504-28 ..."})], [a])
        self.assertEqual([x["nivel"] for x in r], [dc.CONFIRMADO])

    def test_contrato_exige_orgao_e_empresa_ou_municipio(self):
        a = dc.acao("Monitoramento", "SESAB-33", "Hospital Santa Tereza", "Ribeira do Pombal", "SESAB",
                    empresa="Holtz Engenharia Ltda", contratos=dc.contratos_base("006/2023"))
        ok = {"tipo": "Resumo do 10º termo aditivo ao contrato nº 006/2023", "empresa": "Holtz Engenharia Ltda"}
        outra_unidade = {"tipo": "Extrato ... para a execução do Contrato nº 006/2023", "empresa": "—"}
        outro_orgao = dict(ok, secretaria="Secretaria de Infraestrutura (SEINFRA)")
        r = dc.cruzar([diario(ok, outra_unidade, outro_orgao)], [a])
        self.assertEqual(len(r), 1)
        self.assertEqual(r[0]["nivel"], dc.PROVAVEL)
        self.assertIn("6/2023", r[0]["motivo"])

    def test_empresa_exige_municipio_citado(self):
        a = dc.acao("PAC", "254", "Encosta", "Salvador", "14 - Gov. Estado - CONDER", "SEDUR",
                    empresa="Consórcio Kazza STS G7 (Construtora Kazza Ltda/ STS Engenharia Ltda)")
        sedur = "Secretaria de Desenvolvimento Urbano (SEDUR)"
        cita = {"secretaria": sedur, "empresa": "CONSTRUTORA KAZZA LTDA", "objeto": "Encostas localizadas em Salvador"}
        nao_cita = {"secretaria": sedur, "empresa": "CONSTRUTORA KAZZA LTDA", "objeto": "Encostas em Feira de Santana"}
        r = dc.cruzar([diario(cita, nao_cita)], [a])
        self.assertEqual(len(r), 1)
        self.assertIn("Salvador", r[0]["objeto"])

    def test_empresa_com_contrato_diferente_nao_liga(self):
        a = dc.acao("Monitoramento", "SSP-1", "Delegacia", "Anagé", "SSP", empresa="AS ENGENHARIA LTDA",
                    contratos=dc.contratos_base("05/2023"))
        ato = {"secretaria": "Secretaria da Segurança Pública (SSP)", "tipo": "Aditivo ao Contrato nº 09/2024",
               "empresa": "AS ENGENHARIA LTDA", "objeto": "obra em Anagé"}
        self.assertEqual(dc.cruzar([diario(ato)], [a]), [])

    def test_palavra_solta_do_nome_nao_liga_empresas(self):
        # "AJ Consultoria Projetos e Construções" não é "Camel ... e Construções"
        self.assertFalse(dc.chaves_empresa("AJ Consultoria Projetos e Construções Ltda")
                         & dc.chaves_empresa("CAMEL EMPREENDIMENTOS E CONSTRUÇÕES LTDA"))
        self.assertIn("STS ENGENHARIA", dc.chaves_empresa("Consórcio Kazza (Construtora Kazza Ltda/ STS Engenharia Ltda)"))

    def test_contrato_com_varias_obras_fica_com_o_municipio_citado(self):
        ssp = dict(executor="SSP", empresa="AS ENGENHARIA LTDA", contratos=dc.contratos_base("64/2022"))
        acoes = [dc.acao("Monitoramento", "SSP-141", "Pelotão", "Camamu", **ssp),
                 dc.acao("Monitoramento", "SSP-150", "Delegacia", "Nazaré", **ssp)]
        ato = {"secretaria": "Secretaria da Segurança Pública (SSP)", "tipo": "22º Termo Aditivo ao Contrato n.º 64/2022-SSP/DG",
               "empresa": "AS ENGENHARIA LTDA", "objeto": "construção no município de Nazaré/BA"}
        self.assertEqual([x["acao_id"] for x in dc.cruzar([diario(ato)], acoes)], ["SSP-150"])

    def test_contrato_com_empresa_cadastrada_exige_a_empresa_no_ato(self):
        a = dc.acao("Monitoramento", "SESAB-169", "CEPRED", "Salvador", "SESAB", empresa="CONSÓRCIO AVANÇAR",
                    contratos=dc.contratos_base("001/2026"))
        ato = {"tipo": "1º TERMO ADITIVO AO CONTRATO Nº 001/2026", "objeto": "cadeiras de rodas. Salvador - BA, 21/12/2026"}
        self.assertEqual(dc.cruzar([diario(ato)], [a]), [])

    def test_contrato_no_formato_da_seinfra(self):
        # 29/12/2026: "151-CT222-2026/SEINFRA" no DOE e "151-CT222-2026*" na base
        k = "151-CT222/2026"
        for txt in ("151-CT222-2026*", "151–CT222-2026", "151 -CT 222-2026", "151-CT222/2026"):
            self.assertEqual(dc.contratos_base(txt), {k}, txt)
        self.assertEqual(dc.contratos_doe("RESUMO DO CONTRATO DE EMPREITADA Nº 151-CT222-2026/SEINFRA"), {k})
        self.assertEqual(dc.contratos_doe("Termo Aditivo ao Contrato nº 021-CT157/2025"), {"21-CT157/2025"})
        # o número do meio não vira um contrato "157/2025" à parte
        self.assertEqual(dc.contratos_base("021-CT157/2025*"), {"21-CT157/2025"})
        self.assertEqual(dc.contratos_base("CT N.º 002/2026"), {"2/2026"})

    def test_contrato_seinfra_liga_com_orgao_e_empresa(self):
        a = dc.acao("Monitoramento", "COAPI_II-647", "Lote 18", "Alagoinhas", "SEINFRA", "SEINFRA",
                    empresa="QG CONSTRUÇÕES E ENGENHARIA LTDA", contratos=dc.contratos_base("151-CT222-2026*"))
        outra = dc.acao("Monitoramento", "COAPI_II-650", "Lote 21", "Alagoinhas", "SEINFRA", "SEINFRA",
                        empresa="QG CONSTRUÇÕES E ENGENHARIA LTDA", contratos=dc.contratos_base("149-CT220-2026*"))
        ato = {"secretaria": "Secretaria de Infraestrutura (SEINFRA)",
               "tipo": "RESUMO DO CONTRATO DE EMPREITADA Nº 151-CT222-2026/SEINFRA",
               "empresa": "QG CONSTRUÇÕES E ENGENHARIA LTDA", "objeto": "Pavimentação (Alagoinhas)"}
        r = dc.cruzar([diario(ato)], [a, outra])
        self.assertEqual([(x["acao_id"], x["motivo"]) for x in r],
                         [("COAPI_II-647", "Contrato nº 151-CT222/2026, órgão e empresa")])

    def test_siglas_ignoram_palavras_comuns(self):
        self.assertEqual(dc.siglas("14 - Gov. Estado - CONDER"), {"CONDER"})
        self.assertEqual(dc.siglas("CONV/PREF/SESAB"), {"SESAB"})

    def test_sei_formatado(self):
        self.assertEqual(dc._sei_fmt(dc.chave_sei("009.16979.2026.0002994-01")), "009.16979.2026.0002994-01")

    def test_uma_linha_por_ato_e_acao_com_o_melhor_nivel(self):
        a = dc.acao("Monitoramento", "SSP-2", "DT", "Anagé", "SSP", empresa="AS ENGENHARIA LTDA",
                    contratos=dc.contratos_base("05/2023"), seis=["019.5043.2021.0080775-10"])
        ato = {"secretaria": "Secretaria da Segurança Pública (SSP)", "tipo": "Aditivo ao Contrato nº 05/2023",
               "empresa": "AS ENGENHARIA LTDA", "sei": "019.5043.2021.0080775-10", "objeto": "obra em Anagé"}
        r = dc.cruzar([diario(ato)], [a])
        self.assertEqual([x["nivel"] for x in r], [dc.CONFIRMADO])


if __name__ == "__main__":
    unittest.main()
