import webview
import os
import sys
import threading
from motor_planilha import MotorPlanilha


def resource_path(relative_path):
    """ Obtém o caminho absoluto para o recurso, funciona para dev e para PyInstaller """
    try:
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base_path, relative_path)


class Api:
    def __init__(self):
        self._window = None
        self._motor = MotorPlanilha()
        self._logs = []
        self._is_done = False
        self._done_success = False
        self._done_msg = ""

    def set_window(self, window):
        self._window = window

    def minimizar(self):
        if self._window:
            self._window.minimize()

    def fechar(self):
        if self._window:
            self._window.destroy()

    # ──────────────────────────────────────────
    # DIÁLOGOS NATIVOS
    # ──────────────────────────────────────────

    def escolher_arquivo(self):
        """Abre o diálogo nativo para seleção de arquivo (.xlsx ou .csv)."""
        if self._window:
            file_types = ('Planilhas (*.xlsx;*.csv)', 'Excel (*.xlsx)', 'CSV (*.csv)', 'Todos (*.*)')
            result = self._window.create_file_dialog(
                webview.OPEN_DIALOG,
                allow_multiple=False,
                file_types=file_types,
            )
            if result and len(result) > 0:
                return result[0]
        return ""

    def escolher_pasta_exportacao(self):
        """Abre o diálogo nativo para seleção de pasta de destino."""
        if self._window:
            dialog_type = getattr(webview, 'FOLDER_DIALOG', None)
            if dialog_type is None:
                dialog_type = getattr(webview, 'OPEN_DIALOG', 1)
            result = self._window.create_file_dialog(dialog_type)
            if result and len(result) > 0:
                return result[0]
        return ""

    # ──────────────────────────────────────────
    # CARREGAR E ANALISAR PLANILHA
    # ──────────────────────────────────────────

    def carregar_planilha(self, lado, caminho):
        """Carrega uma planilha a partir de um caminho local."""
        try:
            print(f"[INFO] Carregando Planilha {lado}: {caminho}")
            info = self._motor.carregar_planilha(lado, caminho)
            return {"sucesso": True, "dados": info}
        except Exception as e:
            print(f"[ERRO] Falha ao carregar planilha: {e}")
            return {"sucesso": False, "erro": str(e)}

    def carregar_planilha_bytes(self, lado, dados_lista, nome_arquivo):
        """Carrega uma planilha a partir de uma lista de bytes (enviada pelo JS)."""
        try:
            print(f"[INFO] Recebendo arquivo via navegador: {nome_arquivo}")
            dados_bytes = bytes(dados_lista)
            info = self._motor.carregar_planilha(lado, dados_bytes, nome_arquivo)
            return {"sucesso": True, "dados": info}
        except Exception as e:
            import traceback
            print(traceback.format_exc())
            return {"sucesso": False, "erro": str(e)}

    # ──────────────────────────────────────────
    # CRUZAMENTO
    # ──────────────────────────────────────────

    def get_updates(self):
        """Chamado pelo frontend para buscar novos logs (Polling)."""
        updates = {
            "logs": self._logs.copy(),
            "is_done": self._is_done,
            "done_success": self._done_success,
            "done_msg": self._done_msg,
        }
        self._logs.clear()
        if self._is_done:
            self._is_done = False
        return updates

    def iniciar_cruzamento(self, config):
        """Roda o cruzamento em background."""
        self._logs.clear()
        self._is_done = False
        
        # Log inicial para o terminal visual
        self._logs.append({"tipo": "info", "msg": "INICIANDO PROCESSO DE CRUZAMENTO NO MOTOR PANDAS..."})
        
        print("\n" + "="*40)
        print("INICIANDO PROCESSO DE CRUZAMENTO")
        print("="*40)
        
        threading.Thread(
            target=self._run_cruzamento, args=(config,), daemon=True
        ).start()

    def _run_cruzamento(self, config):
        def on_log(tipo, msg):
            print(f"[{tipo.upper()}] {msg}")
            self._logs.append({"tipo": tipo, "msg": msg})

        def on_done(sucesso, msg):
            status = "SUCESSO" if sucesso else "FALHA"
            print(f"\n[{status}] {msg}")
            print("="*40 + "\n")
            self._done_success = sucesso
            self._done_msg = msg
            self._is_done = True

        self._motor.cruzar(config, on_log, on_done)

    # ──────────────────────────────────────────
    # RESULTADOS PAGINADOS
    # ──────────────────────────────────────────

    def obter_pagina(self, pagina, por_pagina=50, filtro="todos"):
        """Retorna uma página de resultados."""
        try:
            return self._motor.obter_pagina(pagina, por_pagina, filtro)
        except Exception as e:
            return {"linhas": [], "total": 0, "pagina": 1, "total_paginas": 0, "erro": str(e)}

    def obter_stats(self):
        """Retorna estatísticas do cruzamento."""
        return self._motor.obter_stats()

    # ──────────────────────────────────────────
    # EXPORTAÇÃO
    # ──────────────────────────────────────────

    def exportar(self, caminho_destino, formato, filtro):
        """Exporta os resultados para arquivo."""
        try:
            print(f"[INFO] Exportando resultados ({filtro}) para: {caminho_destino}")
            caminho = self._motor.exportar(caminho_destino, formato, filtro)
            print(f"[OK] Exportação concluída: {caminho}")
            return {"sucesso": True, "caminho": caminho}
        except Exception as e:
            print(f"[ERRO] Falha na exportação: {e}")
            return {"sucesso": False, "erro": str(e)}


if __name__ == "__main__":
    api = Api()

    html_path = resource_path(os.path.join("ui", "index.html"))

    print("Iniciando Valery UI...")
    
    window = webview.create_window(
        "Valery — Comparador de Planilhas",
        url=html_path,
        js_api=api,
        width=960,
        height=720,
        background_color="#0F172A",
    )

    api.set_window(window)

    webview.start(http_server=True)
