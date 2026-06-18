import os
import re
import unicodedata
import traceback
import pandas as pd
from datetime import datetime


# ──────────────────────────────────────────────
# PASTA SEGURA PARA LOGS (sempre gravável)
# ──────────────────────────────────────────────
PASTA_LOGS = os.path.join(os.path.expanduser("~"), "Documents", "VALERY_LOGS")


class MotorPlanilha:
    """Motor de cruzamento de planilhas usando pandas."""

    def __init__(self):
        self._df_a = None
        self._df_b = None
        self._nome_a = ""
        self._nome_b = ""
        self._resultados = None  # DataFrame com resultado do último cruzamento
        self._stats = {}

    # ──────────────────────────────────────────
    # UTILIDADES
    # ──────────────────────────────────────────

    @staticmethod
    def _normalizar_texto(texto):
        """Remove acentos, converte para upper, strip espaços extras."""
        if pd.isna(texto):
            return ""
        texto = str(texto).strip()
        # Remove acentos
        nfkd = unicodedata.normalize("NFKD", texto)
        sem_acento = "".join(c for c in nfkd if not unicodedata.combining(c))
        # Upper e colapsa espaços múltiplos
        return re.sub(r"\s+", " ", sem_acento.upper())

    @staticmethod
    def _normalizar_codigo(valor):
        """Normaliza código: remove espaços, zeros à esquerda, pontuação."""
        if pd.isna(valor):
            return ""
        texto = str(valor).strip()
        # Remove tudo que não é dígito
        apenas_digitos = re.sub(r"[^0-9]", "", texto)
        if not apenas_digitos:
            return texto.upper().strip()
        # Remove zeros à esquerda mas mantém pelo menos 1 dígito
        return apenas_digitos.lstrip("0") or "0"

    # ──────────────────────────────────────────
    # CARREGAR PLANILHA
    # ──────────────────────────────────────────

    def carregar_planilha(self, lado, origem, nome_arquivo=None) -> dict:
        """
        Carrega uma planilha e retorna informações sobre ela.
        Sempre usa a primeira aba.
        'lado' deve ser 'A' ou 'B'.
        """
        import io

        if isinstance(origem, (bytes, bytearray)):
            buffer = io.BytesIO(origem)
            if not nome_arquivo:
                raise ValueError("Nome do arquivo é obrigatório ao carregar de bytes.")
            ext = os.path.splitext(nome_arquivo)[1].lower()
            origem_final = buffer
            display_name = nome_arquivo
        else:
            if not os.path.exists(origem):
                raise FileNotFoundError(f"Arquivo não encontrado: {origem}")
            ext = os.path.splitext(origem)[1].lower()
            origem_final = origem
            display_name = os.path.basename(origem)

        if ext == ".xlsx":
            df = pd.read_excel(origem_final, sheet_name=0, engine="openpyxl")
        elif ext == ".csv":
            df = self._ler_csv(origem_final)
        else:
            raise ValueError(f"Formato não suportado: {ext}. Use .xlsx ou .csv")

        # Limpar nomes de colunas
        df.columns = [str(c).strip() for c in df.columns]

        # Armazenar no motor
        if lado == 'A':
            self._df_a = df
            self._nome_a = display_name
        else:
            self._df_b = df
            self._nome_b = display_name

        # Preview: primeiras 5 linhas convertidas para dict
        preview_df = df.head(5).fillna("")
        preview = []
        for _, row in preview_df.iterrows():
            preview.append({col: str(val) for col, val in row.items()})

        return {
            "colunas": list(df.columns),
            "preview": preview,
            "total_linhas": len(df),
            "arquivo": display_name,
        }

    def _ler_csv(self, origem) -> pd.DataFrame:
        """Lê CSV com auto-detecção de encoding e separador."""
        import io
        encodings = ["utf-8", "utf-8-sig", "latin-1", "cp1252", "iso-8859-1"]
        separadores = [",", ";", "\t", "|"]

        # Se for buffer, precisamos ler o conteúdo para detectar
        if hasattr(origem, "read"):
            origem.seek(0)
            conteudo_bytes = origem.read()
            origem.seek(0)
        else:
            with open(origem, "rb") as f:
                conteudo_bytes = f.read()

        for enc in encodings:
            try:
                amostra = conteudo_bytes[:4096].decode(enc)
                
                # Tenta detectar o separador
                melhor_sep = max(separadores, key=lambda s: amostra.count(s))

                if hasattr(origem, "seek"): origem.seek(0)
                df = pd.read_csv(origem if not isinstance(origem, str) else origem, encoding=enc, sep=melhor_sep)
                
                if len(df.columns) > 1:
                    return df
                
                # Se só tem 1 coluna, tenta outro separador
                for sep in separadores:
                    if hasattr(origem, "seek"): origem.seek(0)
                    df = pd.read_csv(origem if not isinstance(origem, str) else origem, encoding=enc, sep=sep)
                    if len(df.columns) > 1:
                        return df
                return df
            except Exception:
                continue

        # Fallback final
        if hasattr(origem, "seek"): origem.seek(0)
        return pd.read_csv(origem if not isinstance(origem, str) else origem, encoding="latin-1", sep=";")

    # ──────────────────────────────────────────
    # CRUZAMENTO
    # ──────────────────────────────────────────

    def cruzar(self, config: dict, on_log, on_done):
        """
        Executa o cruzamento entre as planilhas já carregadas.
        """
        inicio = datetime.now()

        try:
            # ── Verificar se planilhas estão em memória ──
            if self._df_a is None or self._df_b is None:
                on_done(False, "Planilhas não carregadas corretamente na memória.")
                return

            on_log("info", f"Processando Planilha A: {self._nome_a}")
            df_a = self._df_a.copy()
            on_log("ok", f"Planilha A pronta: {len(df_a)} linhas")

            on_log("info", f"Processando Planilha B: {self._nome_b}")
            df_b = self._df_b.copy()
            on_log("ok", f"Planilha B pronta: {len(df_b)} linhas")

            # ── Validar colunas ──
            cfg_a = config["planilha_a"]
            cfg_b = config["planilha_b"]
            col_cod_a = cfg_a["col_codigo"]
            col_nome_a = cfg_a.get("col_nome", "")
            col_cod_b = cfg_b["col_codigo"]
            col_nome_b = cfg_b.get("col_nome", "")

            if col_cod_a not in df_a.columns:
                on_done(False, f"Coluna '{col_cod_a}' não encontrada na Planilha A.")
                return
            if col_cod_b not in df_b.columns:
                on_done(False, f"Coluna '{col_cod_b}' não encontrada na Planilha B.")
                return

            # ── Normalizar colunas-chave ──
            on_log("info", "Normalizando dados para comparação...")

            df_a["_cod_norm"] = df_a[col_cod_a].apply(self._normalizar_codigo)
            df_b["_cod_norm"] = df_b[col_cod_b].apply(self._normalizar_codigo)

            tem_nome_a = col_nome_a and col_nome_a in df_a.columns
            tem_nome_b = col_nome_b and col_nome_b in df_b.columns

            if tem_nome_a:
                df_a["_nome_norm_a"] = df_a[col_nome_a].apply(self._normalizar_texto)
            if tem_nome_b:
                df_b["_nome_norm_b"] = df_b[col_nome_b].apply(self._normalizar_texto)

            # ── Prefixar colunas originais para evitar conflito ──
            colunas_a_orig = [c for c in df_a.columns if not c.startswith("_")]
            colunas_b_orig = [c for c in df_b.columns if not c.startswith("_")]

            rename_a = {c: f"A_{c}" for c in colunas_a_orig}
            rename_b = {c: f"B_{c}" for c in colunas_b_orig}

            df_a_prefixed = df_a.rename(columns=rename_a)
            df_b_prefixed = df_b.rename(columns=rename_b)

            # ── Merge por código normalizado ──
            on_log("info", "Executando cruzamento por código...")

            merged = pd.merge(
                df_a_prefixed,
                df_b_prefixed,
                on="_cod_norm",
                how="inner",  # Somente matches
            )

            on_log("ok", f"Cruzamento concluído: {len(merged)} correspondências encontradas")

            # ── Verificar divergências de nome (se colunas de nome foram selecionadas) ──
            if "_nome_norm_a" in merged.columns and "_nome_norm_b" in merged.columns:
                merged["_nome_divergente"] = merged["_nome_norm_a"] != merged["_nome_norm_b"]
                divergentes = int(merged["_nome_divergente"].sum())
                if divergentes > 0:
                    on_log("warn", f"{divergentes} registro(s) com código igual mas nome diferente")
            else:
                merged["_nome_divergente"] = False

            # ── Limpar colunas internas ──
            colunas_exibir = [c for c in merged.columns if not c.startswith("_")]
            resultado_final = merged[colunas_exibir].copy()
            resultado_final["_divergente"] = merged["_nome_divergente"]

            # ── Salvar resultados ──
            self._resultados = resultado_final
            self._stats = {
                "total_a": len(df_a),
                "total_b": len(df_b),
                "matches": len(resultado_final),
                "divergentes": int(merged["_nome_divergente"].sum()),
            }

            # ── Preparar dados para frontend (paginado) ──
            tempo = datetime.now() - inicio
            segundos = int(tempo.total_seconds())

            on_log("ok", f"Processamento finalizado em {segundos}s")
            on_done(True, f"{len(resultado_final)} correspondência(s) encontrada(s) em {segundos}s.")

        except Exception as e:
            self._salvar_log_erro(str(e))
            on_log("err", f"Erro no cruzamento: {e}")
            on_done(False, f"Erro: {e}")

    def obter_pagina(self, pagina: int, por_pagina: int = 50, filtro_divergente: str = "todos") -> dict:
        """
        Retorna uma página dos resultados para exibição no frontend.
        filtro_divergente: 'todos', 'match_nome', 'divergente'
        """
        if self._resultados is None:
            return {"linhas": [], "total": 0, "pagina": 1, "total_paginas": 0}

        df = self._resultados.copy()

        # Aplicar filtro
        if filtro_divergente == "match_nome":
            df = df[df["_divergente"] == False]
        elif filtro_divergente == "divergente":
            df = df[df["_divergente"] == True]

        total = len(df)
        total_paginas = max(1, (total + por_pagina - 1) // por_pagina)
        pagina = max(1, min(pagina, total_paginas))

        inicio = (pagina - 1) * por_pagina
        fim = inicio + por_pagina

        fatia = df.iloc[inicio:fim]

        # Colunas visíveis (sem internas)
        colunas_visiveis = [c for c in fatia.columns if not c.startswith("_")]

        linhas = []
        for _, row in fatia.iterrows():
            linha = {col: str(val) if pd.notna(val) else "" for col, val in row.items() if col in colunas_visiveis}
            linha["_divergente"] = bool(row.get("_divergente", False))
            linhas.append(linha)

        return {
            "linhas": linhas,
            "colunas": colunas_visiveis,
            "total": total,
            "pagina": pagina,
            "total_paginas": total_paginas,
            "stats": self._stats,
        }

    def obter_stats(self) -> dict:
        """Retorna estatísticas do último cruzamento."""
        return self._stats

    # ──────────────────────────────────────────
    # EXPORTAÇÃO
    # ──────────────────────────────────────────

    def exportar(self, caminho_destino: str, formato: str = ".xlsx", filtro: str = "todos") -> str:
        """
        Exporta os resultados para arquivo.
        formato: '.xlsx' ou '.csv'
        filtro: 'todos', 'match_nome', 'divergente'
        """
        if self._resultados is None:
            raise ValueError("Nenhum resultado para exportar. Execute o cruzamento primeiro.")

        df = self._resultados.copy()

        if filtro == "match_nome":
            df = df[df["_divergente"] == False]
        elif filtro == "divergente":
            df = df[df["_divergente"] == True]

        # Remove colunas internas
        colunas_exportar = [c for c in df.columns if not c.startswith("_")]
        df_export = df[colunas_exportar]

        # Monta nome do arquivo
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        nome_arquivo = f"Valery_Cruzamento_{timestamp}{formato}"
        caminho_completo = os.path.join(caminho_destino, nome_arquivo)

        os.makedirs(caminho_destino, exist_ok=True)

        if formato == ".xlsx":
            df_export.to_excel(caminho_completo, index=False, engine="openpyxl")
        elif formato == ".csv":
            df_export.to_csv(caminho_completo, index=False, encoding="utf-8-sig", sep=";")
        else:
            raise ValueError(f"Formato não suportado: {formato}")

        return caminho_completo

    # ──────────────────────────────────────────
    # LOG DE ERRO
    # ──────────────────────────────────────────

    @staticmethod
    def _salvar_log_erro(mensagem: str):
        try:
            os.makedirs(PASTA_LOGS, exist_ok=True)
            caminho_log = os.path.join(PASTA_LOGS, "LOG_DE_ERRO.txt")
            with open(caminho_log, "a", encoding="utf-8") as f:
                f.write(f"\n--- {datetime.now()} ---\n")
                f.write(mensagem + "\n")
                f.write(traceback.format_exc() + "\n")
        except Exception:
            pass
