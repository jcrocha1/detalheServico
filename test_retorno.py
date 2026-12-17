import unittest
from datetime import date, timedelta
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

import detalhe as d


class RegrasDeRetorno(unittest.TestCase):
    def setUp(self):
        self.pessoas = [
            d.Pessoa(i, "SG", nome, "A")
            for i, nome in enumerate(["LIMA", "DIAS", "ALVES", "SILVA", "COSTA"], 1)
        ]

    def afastamento(self, dias, fim=date(2026, 12, 31)):
        return d.Ausencia("LIMA", fim - timedelta(days=dias - 1), fim, "licença")

    def planejar(self, ausencias, registros=None, restricoes=None, **opcoes):
        return d.planejar_mes(
            self.pessoas, 2027, 1, "A", 1, ausencias, restricoes or [], {},
            registros, **opcoes,
        )

    def test_dias_corridos_e_protecao_adicional_das_ferias(self):
        for motivo, esperados in [
            ("saúde", range(3, 10)),
            ("destaque", range(3, 10)),
            ("férias", range(2, 11)),
        ]:
            with self.subTest(motivo=motivo):
                ausencia = d.Ausencia(
                    "LIMA", date(2027, 1, 4), date(2027, 1, 8), motivo,
                    balancear_domingo_ferias=True,
                )
                plano = self.planejar([ausencia])
                self.assertEqual(
                    {dia.day for _, dia in plano.impedidos}, set(esperados)
                )

    def test_virada_de_ano_e_fim_indefinido(self):
        inicio, fim = d.datas_afastamento("30/12", "2/1/27", 2028)
        self.assertEqual(inicio, date(2026, 12, 30))
        ausencias = [
            d.Ausencia("LIMA", inicio, fim, "destaque"),
            d.Ausencia("LIMA", date(2027, 1, 6), date.max, "férias"),
        ]
        plano = self.planejar(ausencias)
        self.assertEqual(
            {dia.day for _, dia in plano.impedidos}, set(range(1, 32)) - {4}
        )
        self.assertFalse(plano.acompanhamentos)

    def test_limites_inclusivos_com_passagens_a_cada_tres_dias(self):
        for dias, esperados in [(89, []), (90, [4]), (179, [4]), (180, [4, 7])]:
            with self.subTest(dias=dias):
                plano = d.planejar_mes(
                    self.pessoas, 2027, 1, "A", 3, [self.afastamento(dias)], [], {}
                )
                self.assertEqual(
                    [d.interpretar_data(a.dia).day for a in plano.acompanhamentos],
                    esperados,
                )
                ultimo = esperados[-1] if esperados else 1
                self.assertIn(("LIMA", date(2027, 1, ultimo)), plano.impedidos)
                self.assertNotIn(("LIMA", date(2027, 1, ultimo + 1)), plano.impedidos)

    def test_continuidade_e_sobreposicao(self):
        registro = self.afastamento(45)
        anteriores = self.afastamento(45, registro.inicio - timedelta(days=1))
        self.assertEqual(len(self.planejar([registro, anteriores]).acompanhamentos), 1)
        self.assertFalse(self.planejar([registro, registro]).acompanhamentos)

    def test_respeita_manual_e_funcao_permitida_sem_duplicar(self):
        manual = d.AcompanhamentoServico(2, "LIMA", "08/01/2027", "OD")
        restricao = d.RestricaoPeriodo(
            "LIMA", date(2027, 1, 1), date.max, "interno",
            so_dia_semana=True, so_operador=True,
        )
        plano = self.planejar([self.afastamento(180)], [manual, manual], [restricao])
        self.assertEqual(
            sorted((a.dia, a.servico) for a in plano.acompanhamentos),
            [("04/01/2027", "OD"), ("08/01/2027", "OD")],
        )
        self.assertIn(("LIMA", date(2027, 1, 7)), plano.impedidos)
        self.assertNotIn(("LIMA", date(2027, 1, 9)), plano.impedidos)

    def test_troca_e_acompanhamento_nao_podem_furar_bloqueio(self):
        ausencias = [self.afastamento(90)]
        manual = d.AcompanhamentoServico(2, "LIMA", "01/01/2027", "AD")
        with self.assertRaisesRegex(ValueError, "LIMA"):
            self.planejar(ausencias, [manual])
        plano = self.planejar(ausencias)
        linhas, _ = d.gerar_escala(
            2027, 1, self.pessoas, ausencias, [], {}, "A", {}, 1, plano=plano
        )
        for linha in linhas[:2]:
            origem = linha["analista_dia"]
            troca = d.TrocaServico(2, origem, linha["data"], "LIMA")
            with self.assertRaisesRegex(ValueError, "LIMA"):
                d.preparar_detalhe_alt(linhas, self.pessoas, [troca], plano, 2027, 1)

    def test_acompanhante_nao_completa_cobertura(self):
        falhas = d.falhas_retem_mes(
            self.pessoas[:4], 2027, 1, "A", [self.afastamento(90)], [], {}, 1
        )
        self.assertEqual(falhas, [(date(2027, 1, 1), "A"), (date(2027, 1, 2), "A")])

    def test_retorno_atravessa_mes_sem_entrar_no_saldo(self):
        ausencias = [self.afastamento(180, date(2027, 1, 29))]
        base, alt, saldos, *_ = d.gerar_detalhe_periodo(
            2027, 1, 2027, 2, self.pessoas, ausencias, [], {}, "A", {}, 1,
            balancear_grupos=False,
        )
        dias = [l["data"] for l in alt if "LIMA (A)" in str(l)]
        self.assertEqual(dias, ["31/01/2027", "01/02/2027"])
        self.assertTrue(all("LIMA" not in str(l) for l in base[:32]))
        self.assertTrue(any("LIMA" in str(l) for l in base[32:]))
        self.assertEqual(saldos[2027, 1][0]["total_servicos"], 0)
        self.assertEqual(saldos[2027, 1][0]["quantidade_retem"], 0)
        with TemporaryDirectory() as pasta, patch.object(d, "BASE_DIR", Path(pasta)), \
                patch.object(d, "SAIDA_DIR", Path(pasta) / "saidas"):
            d.salvar_detalhe_csv(alt[:31], Path(pasta) / "detalhe_2027_01_ALT.csv")
            historico = d.historico_acompanhamentos(self.pessoas, ausencias, date(2027, 2, 1))
            fevereiro = d.planejar_mes(
                self.pessoas, 2027, 2, "A", 1, ausencias, [], {}, historico
            )
            self.assertEqual([a.dia for a in fevereiro.acompanhamentos], ["01/02/2027"])

    def test_periodo_parcial_nao_inventa_acompanhamento_antes_do_inicio(self):
        plano = self.planejar([self.afastamento(90)], automaticos_desde=date(2027, 1, 15))
        self.assertEqual([a.dia for a in plano.acompanhamentos], ["15/01/2027"])
