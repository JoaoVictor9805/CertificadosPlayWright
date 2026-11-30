import tempfile
import unittest
from datetime import date
from pathlib import Path
from unittest.mock import MagicMock, patch

import openpyxl

from src import automacao_hibrida_final as robo


class TestCaminhosENomesCurtos(unittest.TestCase):
    BASE_PRODUCAO = Path(
        r"C:\Users\dp.falavinha\Desktop\RoboSocietario-V2\Resultados"
        r"\CapturasDeTela-Downloads\26-11-2026_13-32-17"
    )

    def test_montar_nome_pasta_com_cnpj_certificado_e_empresas(self):
        pasta_cert = robo.montar_nome_pasta_com_cnpj(
            "FALAVINHA NEXT ASSESSORIA EMPRESARIAL LTDA:20791304000121"
        )
        self.assertEqual(pasta_cert, "FALAVINHA NEXT ASSES_20791304000121")
        self.assertLessEqual(len(pasta_cert), 35)

        pasta_tecsul = robo.montar_nome_pasta_com_cnpj(
            "TECSUL EQUIPAMENTOS E SERVICOS LTDA", "03509766000194"
        )
        self.assertEqual(pasta_tecsul, "TECSUL EQUIPAMENTOS_03509766000194")
        self.assertLessEqual(len(pasta_tecsul), 35)

        pasta_sks = robo.montar_nome_pasta_com_cnpj(
            "SKS AMBIENTAL, INDUSTRIAL E COMÉRCIO DE MÁQUINAS E EQUIPAMENTOS PARA RECICLAGEM LTDA",
            "22834853000161",
        )
        self.assertLessEqual(len(pasta_sks), 35)
        self.assertTrue(pasta_sks.endswith("_22834853000161"))

    def test_filiais_mesmo_prefixo_nao_colidem(self):
        f3 = robo.montar_nome_pasta_com_cnpj(
            "CAPRIGEM COMERCIO DE AUTO PECAS LTDA FILILA 03", "78134731000389"
        )
        f4 = robo.montar_nome_pasta_com_cnpj(
            "CAPRIGEM COMERCIO DE AUTO PECAS LTDA FILILA 04", "78134731000460"
        )
        f6 = robo.montar_nome_pasta_com_cnpj(
            "CAPRIGEM COMERCIO DE AUTO PECAS LTDA FILILA 06", "78134731000621"
        )
        self.assertEqual(len({f3, f4, f6}), 3)
        for nome in (f3, f4, f6):
            self.assertLessEqual(len(nome), 35)

    def test_caminhos_producao_ficam_abaixo_do_limite_windows(self):
        pasta_cert = robo.montar_nome_pasta_com_cnpj(
            "FALAVINHA NEXT ASSESSORIA EMPRESARIAL LTDA:20791304000121"
        )
        pasta_emp = robo.montar_nome_pasta_com_cnpj(
            "SKS AMBIENTAL, INDUSTRIAL E COMÉRCIO DE MÁQUINAS E EQUIPAMENTOS PARA RECICLAGEM LTDA",
            "22834853000161",
        )
        arquivos_teste = [
            ("CaixaPostal", "22834853000161_p1_todas.jpg"),
            ("CaixaPostal", "22834853000161_p2_nao_lidas.jpg"),
            ("CaixaPostal", "22834853000161_p1_sem_msg.jpg"),
            ("CaixaPostal", "22834853000161_filiais_p1_sem_msg.jpg"),
            ("CaixaPostal", "22834853000161_matriz_p2_nao_lidas.jpg"),
            ("Notificacao", "22834853000161_p1.jpg"),
            ("Notificacao", "22834853000161_p2.jpg"),
        ]
        for sub, nome_arq in arquivos_teste:
            caminho = self.BASE_PRODUCAO / pasta_cert / pasta_emp / sub / nome_arq
            self.assertLessEqual(
                len(str(caminho)),
                robo.MAX_PATH_SEGURO,
                f"Caminho excedeu limite: {caminho} ({len(str(caminho))} chars)",
            )

    def test_garantir_caminho_seguro_trunca_pdf_gigante_e_evita_sobrescrita(self):
        with tempfile.TemporaryDirectory() as tmp:
            pasta = (
                Path(tmp)
                / "FALAVINHA NEXT ASSES_20791304000121"
                / "SKS AMBIENTAL INDUST_22834853000161"
                / "ArquivosBaixados"
            )
            nome_gigante = "Notificacao_Fiscalizacao_Trabalhista_" + ("A" * 180) + ".pdf"
            c1 = robo.garantir_caminho_seguro(
                pasta / nome_gigante, limite_total=245, evitar_sobrescrita=True
            )
            self.assertLessEqual(len(str(c1)), 245)
            self.assertEqual(c1.suffix, ".pdf")
            c1.write_bytes(b"%PDF-1.4")

            c2 = robo.garantir_caminho_seguro(
                pasta / nome_gigante, limite_total=245, evitar_sobrescrita=True
            )
            self.assertLessEqual(len(str(c2)), 245)
            self.assertEqual(c2.suffix, ".pdf")
            self.assertNotEqual(c1, c2)


class TestCertificadosEPerfilProprio(unittest.TestCase):
    def setUp(self):
        self.certs_mock = [
            {
                "razao_social": "FALAVINHA NEXT ASSESSORIA EMPRESARIAL LTDA",
                "documento": "20791304000121",
                "nome_completo": "FALAVINHA NEXT ASSESSORIA EMPRESARIAL LTDA:20791304000121",
                "validade": "01/01/2024",
                "status": "EXPIRADO",
            },
            {
                "razao_social": "FALAVINHA NEXT ASSESSORIA EMPRESARIAL LTDA",
                "documento": "20791304000121",
                "nome_completo": "FALAVINHA NEXT ASSESSORIA EMPRESARIAL LTDA:20791304000121",
                "validade": "15/12/2027",
                "status": "VALIDO",
            },
            {
                "razao_social": "EMPRESA VENCIDA LTDA",
                "documento": "11222333000181",
                "nome_completo": "EMPRESA VENCIDA LTDA:11222333000181",
                "validade": "10/05/2025",
                "status": "EXPIRADO",
            },
        ]

    def test_resolver_prioriza_valido_sobre_expirado(self):
        status, info = robo.resolver_certificado_windows(
            "FALAVINHA NEXT ASSESSORIA EMPRESARIAL LTDA:20791304000121", self.certs_mock
        )
        self.assertEqual(status, "VALIDO")
        self.assertEqual(info["validade"], "15/12/2027")

    def test_resolver_por_razao_social_sem_cnpj(self):
        status, info = robo.resolver_certificado_windows(
            "FALAVINHA NEXT ASSESSORIA EMPRESARIAL", self.certs_mock
        )
        self.assertEqual(status, "VALIDO")
        self.assertEqual(info["documento"], "20791304000121")

    def test_resolver_expirado_e_nao_instalado(self):
        status_exp, info_exp = robo.resolver_certificado_windows(
            "EMPRESA VENCIDA LTDA:11222333000181", self.certs_mock
        )
        self.assertEqual(status_exp, "EXPIRADO")
        self.assertEqual(info_exp["validade"], "10/05/2025")

        status_aus, info_aus = robo.resolver_certificado_windows(
            "CERTIFICADO INEXISTENTE LTDA:99888777000166", self.certs_mock
        )
        self.assertEqual(status_aus, "NAO_INSTALADO")
        self.assertIsNone(info_aus)

    def test_eh_cnpj_do_certificado_com_zero_a_esquerda_cortado(self):
        cert = "TECSUL EQUIPAMENTOS E SERVICOS LTDA:03509766000194"
        self.assertTrue(robo.eh_cnpj_do_certificado("03509766000194", cert))
        self.assertTrue(robo.eh_cnpj_do_certificado("3509766000194", cert))
        self.assertFalse(robo.eh_cnpj_do_certificado("17337817000152", cert))

    def test_extrair_documento_com_digitos_no_nome(self):
        cert = "GERMANUS PRINT 3D LTDA:16730816000100"
        self.assertEqual(robo.extrair_documento_certificado(cert), "16730816000100")


class TestModalTrocarPerfilClassificacao(unittest.TestCase):
    def _mock_page_com_alerta(self, texto_alerta: str):
        el_alerta = MagicMock()
        el_alerta.is_visible.return_value = True
        el_alerta.inner_text.return_value = texto_alerta

        locs_alerta = MagicMock()
        locs_alerta.count.return_value = 1
        locs_alerta.nth.return_value = el_alerta

        locs_vazio = MagicMock()
        locs_vazio.count.return_value = 0

        modal = MagicMock()
        modal.count.return_value = 1
        modal.is_visible.return_value = True
        modal.inner_text.return_value = texto_alerta

        def _modal_locator(sel):
            if sel == ".br-message.danger":
                return locs_alerta
            return locs_vazio

        modal.locator.side_effect = _modal_locator

        page = MagicMock()
        modal_wrap = MagicMock()
        modal_wrap.first = modal
        page.locator.return_value = modal_wrap
        return page

    def test_classifica_proprio_usuario(self):
        page = self._mock_page_com_alerta("CNPJ deve ser diferente do usuário logado")
        cod, msg = robo._ler_mensagem_erro_modal_trocar_perfil(page)
        self.assertEqual(cod, "PROPRIO_USUARIO")
        self.assertIn("diferente do usuário logado", msg)

    def test_classifica_sem_procuracao_com_texto_real_det(self):
        texto = (
            "Não existe procuração entre J E A ASSESSORIA EMPRESARIAL LTDA e "
            "03.509.766/0001-94 para o Domicílio Eletrônico Trabalhista"
        )
        page = self._mock_page_com_alerta(texto)
        cod, msg = robo._ler_mensagem_erro_modal_trocar_perfil(page)
        self.assertEqual(cod, "SEM_PROCURACAO")
        self.assertEqual(msg, texto)

    def test_classifica_cnpj_invalido(self):
        page = self._mock_page_com_alerta("CNPJ inválido")
        cod, msg = robo._ler_mensagem_erro_modal_trocar_perfil(page)
        self.assertEqual(cod, "CNPJ_RECUSADO_DET")
        self.assertIn("inválido", msg)

    def test_limpa_ruido_br_message_e_modal_inteiro(self):
        msg_br = (
            "Mensagem de Erro Não existe procuração entre J E A ASSESSORIA EMPRESARIAL LTDA e "
            "39.407.892/0001-85 para o Domicílio Eletrônico Trabalhista Fechar"
        )
        self.assertEqual(
            robo._limpar_texto_alerta_det(msg_br),
            "Não existe procuração entre J E A ASSESSORIA EMPRESARIAL LTDA e 39.407.892/0001-85 para o Domicílio Eletrônico Trabalhista",
        )

        msg_modal = (
            "Trocar Perfil Mensagem de Erro Não existe procuração entre J E A ASSESSORIA EMPRESARIAL LTDA e "
            "03.509.766/0001-94 para o Domicílio Eletrônico Trabalhista Fechar Perfil (Obrigatório) "
            "Procurador Empregador a ser Representado (Obrigatório) CancelarSelecionar"
        )
        self.assertEqual(
            robo._limpar_texto_alerta_det(msg_modal),
            "Não existe procuração entre J E A ASSESSORIA EMPRESARIAL LTDA e 03.509.766/0001-94 para o Domicílio Eletrônico Trabalhista",
        )


class TestEstabilidadeLoadingERetry(unittest.TestCase):
    def test_timeout_loading_padrao_sessenta_segundos(self):
        self.assertEqual(robo.TIMEOUT_LOADING_DET_S, 60.0)

    def test_loading_det_ativo_ignora_host_vazio_sem_modal(self):
        page = MagicMock()
        page.is_closed.return_value = False
        page.evaluate.return_value = False
        self.assertFalse(robo._loading_det_ativo(page))
        js_expr = page.evaluate.call_args[0][0]
        self.assertIn("app-loading .modal", js_expr)
        self.assertIn("elementFromPoint", js_expr)
        self.assertNotIn("'app-loading .modal, app-loading, .br-loading'", js_expr)

    def test_aguardar_loading_det_retorna_imediato_sem_sleep_quando_sem_loading(self):
        page = MagicMock()
        page.is_closed.return_value = False
        with patch.object(robo, "_loading_det_ativo", return_value=False), patch.object(
            robo.time, "sleep"
        ) as mock_sleep:
            ok = robo._aguardar_loading_det(page, "03509766000194", "teste", timeout_s=60.0)
        self.assertTrue(ok)
        mock_sleep.assert_not_called()

    def test_clicar_botao_certificado_nao_rola_quando_ja_no_det(self):
        with patch.object(
            robo, "_janela_chrome_ja_no_det", return_value=True
        ), patch.object(
            robo, "rolar_pagina_para_baixo_total"
        ) as mock_scroll, patch.object(robo.time, "sleep"):
            res = robo.clicar_botao_certificado_garantido(timeout_segundos=5)
        self.assertEqual(res, "JA_NO_DET")
        mock_scroll.assert_not_called()

    def test_ler_mensagem_erro_modal_via_js_rapido(self):
        page = MagicMock()
        page.evaluate.return_value = {
            "usado": True,
            "textos": [
                "Mensagem de Erro Não existe procuração entre X e Y para o Domicílio Eletrônico Trabalhista Fechar"
            ],
        }
        cod, msg = robo._ler_mensagem_erro_modal_trocar_perfil(page)
        self.assertEqual(cod, "SEM_PROCURACAO")
        self.assertEqual(
            msg,
            "Não existe procuração entre X e Y para o Domicílio Eletrônico Trabalhista",
        )
        page.locator.assert_not_called()

    def test_aguardar_loading_det_espera_limpar_sem_rolar_tela(self):
        page = MagicMock()
        page.is_closed.return_value = False
        # Simula 2 ciclos com loading ativo e depois loading desaparece
        with patch.object(
            robo, "_loading_det_ativo", side_effect=[True, True, False, False]
        ), patch.object(
            robo, "sessao_det_expirada", return_value=False
        ), patch.object(robo.time, "sleep"):
            ok = robo._aguardar_loading_det(page, "03509766000194", "teste", timeout_s=60.0)
        self.assertTrue(ok)
        page.mouse.assert_not_called()

    def test_clicar_elemento_estavel_nao_rola_se_ja_visivel_e_rola_se_fora_da_tela(self):
        page = MagicMock()
        locator_visivel = MagicMock()
        locator_visivel.evaluate.return_value = False  # Já está na viewport

        with patch.object(robo, "_aguardar_loading_det", return_value=True):
            robo._clicar_elemento_estavel(page, locator_visivel, "123", "CAIXA POSTAL")

        # Só deve chamar evaluate uma vez (checagem da viewport), sem scrollIntoView
        self.assertEqual(locator_visivel.evaluate.call_count, 1)
        locator_visivel.click.assert_called_once()

        locator_fora = MagicMock()
        locator_fora.evaluate.side_effect = [True, None]  # Fora da viewport -> chama scrollIntoView
        with patch.object(robo, "_aguardar_loading_det", return_value=True), patch.object(robo.time, "sleep"):
            robo._clicar_elemento_estavel(page, locator_fora, "123", "CAIXA POSTAL")
        self.assertEqual(locator_fora.evaluate.call_count, 2)
        self.assertIn("scrollIntoView", locator_fora.evaluate.call_args_list[1][0][0])

    def test_clicar_elemento_estavel_retenta_se_app_loading_interceptar(self):
        page = MagicMock()
        locator = MagicMock()
        locator.evaluate.return_value = False
        locator.click.side_effect = [
            Exception("<div class='modal'> from <app-loading> subtree intercepts pointer events"),
            None,
        ]
        with patch.object(robo, "_aguardar_loading_det", return_value=True):
            robo._clicar_elemento_estavel(page, locator, "123", "CAIXA POSTAL")
        self.assertEqual(locator.click.call_count, 2)

    def test_retry_recarrega_pagina_e_repete_uma_vez(self):
        page = MagicMock()
        page.url = "https://det.sit.trabalho.gov.br/servicos"
        with patch.object(
            robo,
            "processar_item_det",
            side_effect=[
                (False, "FALHA_SISTEMA", "Timeout loading"),
                (True, "SUCESSO", "4 arquivo(s) guardado(s)"),
            ],
        ) as mock_proc, patch.object(
            robo, "_aguardar_loading_det", return_value=True
        ), patch.object(
            robo, "rolar_pagina_para_o_topo"
        ), patch.object(robo.time, "sleep"):
            ok, status, detalhe = robo.processar_item_det_com_retry(
                page=page,
                item_id="17337817000152",
                idx_item=1,
                total_itens=1,
                screenshots_dir=Path("."),
                hoje_date=date(2026, 11, 30),
                perfil_ref=[0],
            )
        self.assertTrue(ok)
        self.assertEqual(status, "SUCESSO")
        self.assertIn("recarregar página", detalhe)
        page.reload.assert_called_once()
        self.assertEqual(mock_proc.call_count, 2)


class TestCircuitBreakerEPreValidacao(unittest.TestCase):
    def _executar_sessao_simulada(self, cnpjs, resultados_por_cnpj, certs=None, consulta_ok=False):
        cert_chave = "FALAVINHA NEXT ASSESSORIA EMPRESARIAL LTDA:20791304000121"
        mapa_itens = {
            (cert_chave, doc): robo.ItemExecucao(doc, cert_chave, f"EMPRESA {idx}")
            for idx, doc in enumerate(cnpjs, start=1)
        }
        counter = [0]

        def fake_processar(**kwargs):
            return resultados_por_cnpj[kwargs["item_id"]]

        with tempfile.TemporaryDirectory() as tmp:
            base = Path(tmp)
            shots = base / "Resultados" / "CapturasDeTela-Downloads" / "26-11-2026_13-32-17"
            shots.mkdir(parents=True, exist_ok=True)
            with patch.object(
                robo,
                "abrir_sessao_det_certificado",
                return_value=(True, None, None, None, MagicMock()),
            ) as mock_abrir, patch.object(
                robo, "processar_item_det_com_retry", side_effect=fake_processar
            ), patch.object(
                robo, "encerrar_sessao_det_navegador"
            ), patch.object(
                robo, "salvar_relatorio_execucao"
            ), patch.object(
                robo.time, "sleep"
            ):
                robo.processar_sessao_certificado(
                    cert_alvo=cert_chave,
                    lista_cnpjs=cnpjs,
                    mapa_itens=mapa_itens,
                    rodada=1,
                    num_grupo=1,
                    total_grupos=1,
                    total_itens=len(cnpjs),
                    item_global_counter=counter,
                    screenshots_dir=shots,
                    hoje_date=date(2026, 11, 28),
                    base_dir=base,
                    execucao_dt_str="28-11-2026_21-00-00",
                    certs_instalados=certs,
                    consulta_certs_ok=consulta_ok,
                )
                return mapa_itens, mock_abrir.call_count

    def test_sem_procuracao_e_invalido_nao_interrompem_lote(self):
        cnpjs = [f"0000000000010{i}" for i in range(1, 7)]
        resultados = {
            cnpjs[0]: (False, "SEM_PROCURACAO", "Não existe procuração"),
            cnpjs[1]: (False, "SEM_PROCURACAO", "Não existe procuração"),
            cnpjs[2]: (False, "SEM_PROCURACAO", "Não existe procuração"),
            cnpjs[3]: (False, "CNPJ_RECUSADO_DET", "CNPJ inválido"),
            cnpjs[4]: (False, "SEM_PROCURACAO", "Não existe procuração"),
            cnpjs[5]: (True, "SUCESSO", "4 arquivo(s) guardado(s)"),
        }
        mapa, abrir_calls = self._executar_sessao_simulada(cnpjs, resultados)
        self.assertEqual(abrir_calls, 1)
        cert = "FALAVINHA NEXT ASSESSORIA EMPRESARIAL LTDA:20791304000121"
        self.assertEqual(mapa[(cert, cnpjs[5])].status_final, "SUCESSO")
        for doc in cnpjs[:3]:
            self.assertEqual(mapa[(cert, doc)].status_final, "SEM_PROCURACAO")

    def test_tres_falhas_tecnicas_seguidas_ainda_interrompem(self):
        cnpjs = [f"0000000000020{i}" for i in range(1, 6)]
        resultados = {
            cnpjs[0]: (False, "FALHA_SISTEMA", "Erro 1"),
            cnpjs[1]: (False, "FALHA_SISTEMA", "Erro 2"),
            cnpjs[2]: (False, "FALHA_SISTEMA", "Erro 3"),
            cnpjs[3]: (True, "SUCESSO", "ok"),
            cnpjs[4]: (True, "SUCESSO", "ok"),
        }
        mapa, _ = self._executar_sessao_simulada(cnpjs, resultados)
        cert = "FALAVINHA NEXT ASSESSORIA EMPRESARIAL LTDA:20791304000121"
        self.assertEqual(mapa[(cert, cnpjs[2])].status_final, "FALHA_SISTEMA")
        self.assertEqual(mapa[(cert, cnpjs[3])].status_final, "NAO_EXECUTADO")
        self.assertEqual(mapa[(cert, cnpjs[4])].status_final, "NAO_EXECUTADO")

    def test_certificado_nao_instalado_pula_sem_abrir_chrome_e_nao_vai_para_pendentes(self):
        cnpjs = ["03509766000194", "17337817000152"]
        mapa, abrir_calls = self._executar_sessao_simulada(
            cnpjs, resultados_por_cnpj={}, certs=[], consulta_ok=True
        )
        self.assertEqual(abrir_calls, 0)
        for it in mapa.values():
            self.assertEqual(it.status_final, "CERTIFICADO_NAO_INSTALADO")

        with tempfile.TemporaryDirectory() as tmp:
            pendentes_path = robo.salvar_planilha_pendentes(Path(tmp), list(mapa.values()))
            self.assertIsNone(pendentes_path)


class TestDeduplicacaoEChaveComposta(unittest.TestCase):
    def test_mesmo_cnpj_em_dois_certificados_e_duplicata_identica(self):
        with tempfile.TemporaryDirectory() as tmp:
            base = Path(tmp)
            pasta_planilhas = base / "PlanilhasBase"
            pasta_planilhas.mkdir(parents=True, exist_ok=True)
            excel = pasta_planilhas / "CNPJs.xlsx"

            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "CNPJs_consultados"
            ws.append(["CNPJ", "Certificado", "Nome da Empresa"])
            ws.append(["03509766000194", "CERT A:11111111000111", "EMPRESA A"])
            ws.append(["03509766000194", "CERT A:11111111000111", "EMPRESA A"])  # duplicada idêntica
            ws.append(["03509766000194", "CERT B:22222222000122", "EMPRESA A"])  # outro certificado
            wb.save(str(excel))
            wb.close()

            with patch.object(
                robo, "consultar_certificados_instalados_windows", return_value=(True, [])
            ), patch.object(
                robo, "liberar_porta_se_ocupada"
            ), patch.object(
                robo, "matar_processos_chrome_automacao"
            ), patch.object(
                robo, "abrir_sessao_det_certificado"
            ) as mock_abrir:
                robo.executar_robo_hibrido(base_dir=base, planilha_especifica=str(excel))
                # Nenhum certificado estava instalado -> não abriu Chrome nenhuma vez
                self.assertEqual(mock_abrir.call_count, 0)

            relatorios = list((base / "Resultados" / "Relatorios").glob("Relatorio_Execucao_*.xlsx"))
            self.assertEqual(len(relatorios), 1)
            wb_rel = openpyxl.load_workbook(str(relatorios[0]))
            ws_rel = wb_rel.active
            # Cabeçalho + 2 linhas únicas (mesmo CNPJ em CERT A e CERT B; duplicata de CERT A ignorada)
            self.assertEqual(ws_rel.max_row, 3)
            certs_no_rel = [ws_rel.cell(row=r, column=3).value for r in (2, 3)]
            status_no_rel = [ws_rel.cell(row=r, column=8).value for r in (2, 3)]
            self.assertEqual(certs_no_rel, ["CERT A:11111111000111", "CERT B:22222222000122"])
            self.assertEqual(status_no_rel, ["CERTIFICADO_NAO_INSTALADO", "CERTIFICADO_NAO_INSTALADO"])
            wb_rel.close()


class TestPrimeiroAcessoEPrintUnico(unittest.TestCase):
    def test_detectar_primeiro_acesso_cadastro_por_url_e_banner(self):
        page = MagicMock()
        page.is_closed.return_value = False
        page.url = "https://det.sit.trabalho.gov.br/cadastro"
        page.evaluate.return_value = {
            "body": "Dados Cadastrais\nAo acessar o sistema pela primeira vez, é necessário cadastrar a frase de segurança e, pelo menos, um e-mail para prosseguir.",
            "alertas": [
                "Ao acessar o sistema pela primeira vez, é necessário cadastrar a frase de segurança e, pelo menos, um e-mail para prosseguir."
            ],
        }
        detectado, msg = robo._detectar_primeiro_acesso_cadastro(page)
        self.assertTrue(detectado)
        self.assertIn("frase de segurança", msg)

        page_normal = MagicMock()
        page_normal.is_closed.return_value = False
        page_normal.url = "https://det.sit.trabalho.gov.br/servicos"
        page_normal.evaluate.return_value = {
            "body": "DET - Domicílio Eletrônico Trabalhista\nCAIXA POSTAL\nNOTIFICAÇÕES",
            "alertas": [],
        }
        detectado_normal, msg_normal = robo._detectar_primeiro_acesso_cadastro(page_normal)
        self.assertFalse(detectado_normal)
        self.assertEqual(msg_normal, "")

    def test_processar_item_primeiro_acesso_salva_print_unico_sem_retry(self):
        with tempfile.TemporaryDirectory() as tmp:
            screenshots_dir = Path(tmp)
            pasta_item = screenshots_dir / robo.montar_nome_pasta_com_cnpj("JR PECAS LTDA", "62505241000140")
            pasta_item.mkdir(parents=True, exist_ok=True)
            # Garante que print residual de erro anterior seja removido
            (pasta_item / "erro_Abrindo a Caixa Postal.jpg").write_bytes(b"old")

            page = MagicMock()
            page.is_closed.return_value = False
            page.url = "https://det.sit.trabalho.gov.br/servicos"

            card_cp = MagicMock()
            card_cp.is_visible.return_value = False
            locator_map = {
                ".cardListItem:has(span.title:has-text('CAIXA POSTAL'))": card_cp,
            }
            btn_loc = MagicMock()
            modal_loc = MagicMock()
            modal_loc.locator.return_value.first = btn_loc

            def fake_locator(sel):
                if sel in locator_map:
                    return locator_map[sel]
                m = MagicMock()
                m.first = m
                return m

            page.locator.side_effect = fake_locator

            def fake_screenshot(path, type="jpeg"):
                Path(path).write_bytes(b"fakejpeg")

            page.screenshot.side_effect = fake_screenshot

            detect_calls = [0]

            def fake_detectar(p):
                detect_calls[0] += 1
                if detect_calls[0] >= 2:
                    return True, robo.MSG_PADRAO_PRIMEIRO_ACESSO
                return False, ""

            perfil_ref = [0]
            with patch.object(robo, "sessao_det_expirada", return_value=False), patch.object(
                robo, "_aguardar_loading_det", return_value=True
            ), patch.object(
                robo, "rolar_pagina_para_o_topo"
            ), patch.object(
                robo, "_limpar_tooltips_e_cursor"
            ), patch.object(
                robo, "_clicar_elemento_estavel"
            ), patch.object(
                robo, "_selecionar_opcao_dropdown_perfil", return_value=True
            ), patch.object(
                robo, "_preencher_campo_empregador_modal"
            ), patch.object(
                robo, "_obter_container_modal_trocar_perfil", return_value=modal_loc
            ), patch.object(
                robo, "_aguardar_resultado_trocar_perfil", return_value=("SUCESSO", "")
            ), patch.object(
                robo, "_detectar_primeiro_acesso_cadastro", side_effect=fake_detectar
            ), patch.object(robo.time, "sleep"):
                ok, status, detalhe = robo.processar_item_det_com_retry(
                    page=page,
                    item_id="62505241000140",
                    idx_item=1,
                    total_itens=2,
                    screenshots_dir=screenshots_dir,
                    hoje_date=date(2026, 11, 30),
                    perfil_ref=perfil_ref,
                    nome_empresa="JR PECAS LTDA",
                )

            self.assertFalse(ok)
            self.assertEqual(status, "PRIMEIRO_ACESSO_CADASTRO")
            self.assertIn("frase de segurança", detalhe)
            # Não deve chamar page.goto (retry) porque PRIMEIRO_ACESSO_CADASTRO não repete
            page.goto.assert_not_called()
            arquivos = sorted(p.name for p in pasta_item.iterdir() if p.is_file())
            self.assertEqual(arquivos, ["62505241000140_primeiro_acesso.jpg"])

    def test_falha_sistema_com_retry_mantem_no_maximo_um_print_erro(self):
        with tempfile.TemporaryDirectory() as tmp:
            screenshots_dir = Path(tmp)
            pasta_item = screenshots_dir / robo.montar_nome_pasta_com_cnpj("EMPRESA TESTE LTDA", "17337817000152")
            pasta_item.mkdir(parents=True, exist_ok=True)
            # Simula print residual com nome antigo de etapa diferente
            (pasta_item / "erro_Abrindo a Caixa Postal.jpg").write_bytes(b"old")

            page = MagicMock()
            page.is_closed.return_value = False
            page.url = "https://det.sit.trabalho.gov.br/servicos"
            page.locator.return_value.wait_for.side_effect = TimeoutError("Timeout 60000ms")

            def fake_screenshot(path, type="jpeg"):
                Path(path).write_bytes(b"newerr")

            page.screenshot.side_effect = fake_screenshot

            with patch.object(robo, "sessao_det_expirada", return_value=False), patch.object(
                robo, "_aguardar_loading_det", return_value=True
            ), patch.object(
                robo, "_detectar_primeiro_acesso_cadastro", return_value=(False, "")
            ), patch.object(
                robo, "_limpar_tooltips_e_cursor"
            ), patch.object(
                robo, "rolar_pagina_para_o_topo"
            ), patch.object(robo.time, "sleep"):
                ok, status, _ = robo.processar_item_det_com_retry(
                    page=page,
                    item_id="17337817000152",
                    idx_item=1,
                    total_itens=1,
                    screenshots_dir=screenshots_dir,
                    hoje_date=date(2026, 11, 30),
                    perfil_ref=[0],
                    nome_empresa="EMPRESA TESTE LTDA",
                )

            self.assertFalse(ok)
            self.assertEqual(status, "FALHA_SISTEMA")
            arquivos = sorted(p.name for p in pasta_item.iterdir() if p.is_file())
            self.assertEqual(arquivos, ["erro_execucao.jpg"])

    def test_sessao_pula_primeiro_acesso_e_reinicia_sessao_para_proximo_cnpj(self):
        cert = "FALAVINHA NEXT:20791304000121"
        cnpjs = ["62505241000140", "37873105000165"]
        mapa = {
            (cert, "62505241000140"): robo.ItemExecucao("62505241000140", cert, "JR PECAS"),
            (cert, "37873105000165"): robo.ItemExecucao("37873105000165", cert, "PROXIMA EMPRESA"),
        }

        abrir_calls = []

        def fake_abrir(**kwargs):
            abrir_calls.append(list(kwargs.get("lista_cnpjs_pendentes") or []))
            return True, MagicMock(), MagicMock(), MagicMock(), MagicMock()

        def fake_proc(**kwargs):
            item_id = kwargs["item_id"]
            if item_id == "62505241000140":
                kwargs["perfil_ref"][0] = 1
                return False, "PRIMEIRO_ACESSO_CADASTRO", robo.MSG_PADRAO_PRIMEIRO_ACESSO
            return True, "SUCESSO", "4 arquivo(s) guardado(s)"

        with tempfile.TemporaryDirectory() as tmp:
            base = Path(tmp)
            with patch.object(robo, "abrir_sessao_det_certificado", side_effect=fake_abrir), patch.object(
                robo, "processar_item_det_com_retry", side_effect=fake_proc
            ), patch.object(robo, "encerrar_sessao_det_navegador") as mock_encerrar, patch.object(
                robo, "salvar_relatorio_execucao", return_value=base / "Rel.xlsx"
            ), patch.object(robo.time, "sleep"):
                ok = robo.processar_sessao_certificado(
                    cert_alvo=cert,
                    lista_cnpjs=cnpjs,
                    mapa_itens=mapa,
                    rodada=1,
                    num_grupo=1,
                    total_grupos=1,
                    total_itens=2,
                    item_global_counter=[0],
                    screenshots_dir=base,
                    hoje_date=date(2026, 11, 30),
                    base_dir=base,
                    execucao_dt_str="2026-11-30_13-50-00",
                    consulta_certs_ok=False,
                )

            self.assertTrue(ok)
            self.assertEqual(len(abrir_calls), 2)
            self.assertEqual(abrir_calls[1], ["37873105000165"])
            self.assertGreaterEqual(mock_encerrar.call_count, 2)
            self.assertEqual(mapa[(cert, "62505241000140")].status_final, "PRIMEIRO_ACESSO_CADASTRO")
            self.assertEqual(mapa[(cert, "37873105000165")].status_final, "SUCESSO")
            pendentes = robo.salvar_planilha_pendentes(base, list(mapa.values()))
            self.assertIsNone(pendentes)


if __name__ == "__main__":
    unittest.main()
