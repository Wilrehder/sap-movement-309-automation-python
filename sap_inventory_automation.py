import time
import sys
import os
import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox
from tkinter import ttk

# Requer SAP GUI Scripting + pywin32 no Windows
import win32com.client as win32


# ============================================================
# CAMINHO DE RECURSOS (FUNCIONA NO .PY E NO .EXE)
# ============================================================

def resource_path(relative_path: str) -> str:
    """
    Retorna o caminho absoluto do recurso, funcionando tanto
    em execução normal (.py) quanto empacotado pelo PyInstaller (.exe).
    """
    try:
        base_path = sys._MEIPASS  # diretório temporário criado pelo PyInstaller
    except Exception:
        base_path = os.path.abspath(".")
    return os.path.join(base_path, relative_path)


# Ícone opcional (se não existir, o app segue normal)
ICON_PATH = "assets/app.ico"


# ============================================================
# EXCEÇÃO PARA CANCELAMENTO IMEDIATO
# ============================================================

class CanceladoPeloUsuario(Exception):
    """Exceção usada para interromper imediatamente a execução da linha atual."""
    pass


# ============================================================
# MINI INTERFACE PARA ESCOLHER / SALVAR ARQUIVOS
# ============================================================

def selecionar_arquivo():
    caminho_selecionado = {"valor": None}

    def acao_procurar():
        caminho = filedialog.askopenfilename(
            title="Selecione o memorando (Excel)",
            filetypes=[("Planilhas Excel", "*.xlsx *.xls")]
        )
        if caminho:
            caminho_selecionado["valor"] = caminho
            janela.destroy()

    janela = tk.Tk()
    janela.title("SAP Automation - From Excel")
    janela.geometry("520x180")

    try:
        janela.iconbitmap(resource_path(ICON_PATH))
    except Exception:
        pass

    lbl_msg = tk.Label(
        janela,
        text="Selecione o memorando (Excel) para iniciar",
        font=("Segoe UI", 12)
    )
    lbl_msg.pack(pady=25)

    btn_procurar = tk.Button(
        janela,
        text="Procurar",
        font=("Segoe UI", 10, "bold"),
        width=16,
        command=acao_procurar
    )
    btn_procurar.pack(pady=8)

    janela.mainloop()

    if not caminho_selecionado["valor"]:
        messagebox.showerror("Erro", "Nenhum arquivo selecionado.")
        raise SystemExit(1)

    return caminho_selecionado["valor"]


def salvar_arquivo():
    root = tk.Tk()
    root.withdraw()

    try:
        root.iconbitmap(resource_path(ICON_PATH))
    except Exception:
        pass

    caminho = filedialog.asksaveasfilename(
        title="Salvar resultado",
        defaultextension=".xlsx",
        filetypes=[("Planilhas Excel", "*.xlsx")]
    )
    root.destroy()

    if not caminho:
        messagebox.showerror("Erro", "Nenhum local de salvamento selecionado.")
        raise SystemExit(1)

    return caminho


# ============================================================
# JANELA DE STATUS (com barra de progresso + ETA)
# ============================================================

class JanelaStatus:
    def __init__(self):
        self.root = tk.Tk()
        self.root.title("SAP Automation - Execução")
        self.root.geometry("600x340")

        try:
            self.root.iconbitmap(resource_path(ICON_PATH))
        except Exception:
            pass

        self.lbl_titulo = tk.Label(
            self.root,
            text="Automação SAP (Excel-driven)",
            font=("Segoe UI", 13, "bold")
        )
        self.lbl_titulo.pack(pady=8)

        self.lbl_linha = tk.Label(self.root, text="Linha atual:", font=("Segoe UI", 10))
        self.lbl_linha.pack(pady=5)

        self.lbl_detalhes = tk.Label(
            self.root,
            text="",
            font=("Segoe UI", 9),
            wraplength=560,
            justify="left"
        )
        self.lbl_detalhes.pack(pady=5)

        self.progress = ttk.Progressbar(
            self.root,
            orient="horizontal",
            length=480,
            mode="determinate",
            maximum=100
        )
        self.progress.pack(pady=6)

        self.lbl_eta = tk.Label(
            self.root,
            text="Estimativa de término: calculando...",
            font=("Segoe UI", 8, "italic")
        )
        self.lbl_eta.pack(pady=2)

        self.lbl_status = tk.Label(
            self.root,
            text="Status...",
            font=("Segoe UI", 9, "italic"),
            fg="black"
        )
        self.lbl_status.pack(pady=6)

        self.cancelado = False
        self.fechada = False

        self.btn_cancelar = tk.Button(
            self.root,
            text="Cancelar",
            font=("Segoe UI", 10, "bold"),
            width=12,
            bg="#cc0000",
            fg="white",
            command=self._on_cancelar
        )
        self.btn_cancelar.pack(pady=10)

        self.root.protocol("WM_DELETE_WINDOW", self._on_close)
        self.root.update()

    def _on_close(self):
        self.cancelado = True
        self.fechada = True
        try:
            self.root.destroy()
        except Exception:
            pass

    def _on_cancelar(self):
        self.cancelado = True
        self.set_status("Cancelando...", tipo="aviso")

    def set_status(self, texto, tipo="info"):
        cores = {
            "ok": "#008000",
            "erro": "#cc0000",
            "aviso": "#e69100",
            "info": "black"
        }
        self.lbl_status.config(text=texto, fg=cores.get(tipo, "black"))
        self.root.update_idletasks()
        self.root.update()

    def atualizar(self, texto_linha=None, texto_detalhes=None, texto_status=None,
                  progresso=None, tipo_status="info", texto_eta=None):
        if self.fechada:
            return

        if texto_linha is not None:
            self.lbl_linha.config(text=texto_linha)
        if texto_detalhes is not None:
            self.lbl_detalhes.config(text=texto_detalhes)
        if texto_eta is not None:
            self.lbl_eta.config(text=texto_eta)

        if progresso is not None:
            try:
                self.progress["value"] = progresso
            except Exception:
                pass

        if texto_status is not None:
            self.set_status(texto_status, tipo=tipo_status)
        else:
            self.root.update_idletasks()
            self.root.update()


# ============================================================
# UTILITÁRIOS
# ============================================================

def formatar_tempo(segundos: float) -> str:
    if segundos < 0:
        segundos = 0
    segundos = int(segundos)
    minutos, s = divmod(segundos, 60)
    horas, m = divmod(minutos, 60)

    partes = []
    if horas > 0:
        partes.append(f"{horas} h")
    if m > 0:
        partes.append(f"{m} min")
    partes.append(f"{s} s")
    return " ".join(partes)


def pega_valor(linha, nomes, obrigatorio=True, padrao=""):
    for nome in nomes:
        if nome in linha.index and pd.notna(linha[nome]):
            return str(linha[nome]).strip()

    if obrigatorio:
        raise KeyError(f"Coluna não encontrada. Esperado: {nomes} | Encontrado: {list(linha.index)}")

    return padrao


def checar_cancelamento(janela: JanelaStatus):
    if janela.cancelado:
        raise CanceladoPeloUsuario("Execução cancelada pelo usuário.")


# ============================================================
# PLANILHA
# ============================================================

def carregar_planilha(caminho):
    df = pd.read_excel(caminho)

    # colunas de saída (sem acento pra evitar bagunça em ambiente)
    if "Observacao_RPA" not in df.columns:
        df["Observacao_RPA"] = ""
    if "Status_Execucao" not in df.columns:
        df["Status_Execucao"] = ""

    colunas_principais = [
        "Centro",
        "Material_Origem",
        "Deposito_Origem",
        "Material_Destino",
        "Deposito_Destino",
        "Quantidade",
        "Lote_Origem",
        "Lote_Destino",
        "Reference",
    ]
    existentes = [c for c in colunas_principais if c in df.columns]
    if existentes:
        df = df.dropna(subset=existentes, how="all").reset_index(drop=True)

    return df


# ============================================================
# SAP
# ============================================================

def conectar_sap():
    """
    Conecta na sessão atual do SAP GUI.
    Pré-requisito: SAP GUI Scripting habilitado e usuário logado.
    """
    SapGuiAuto = win32.GetObject("SAPGUI")
    application = SapGuiAuto.GetScriptingEngine
    connection = application.Children(0)
    session = connection.Children(0)
    return session


def executar_movimento(session, linha, reference, janela: JanelaStatus):
    """
    Exemplo baseado em MB1B movimento 309.
    - Lê campos do Excel
    - Preenche cabeçalho + item
    - (Se existir) preenche campo de referência/nota com "Reference"
    - Grava e retorna a mensagem do SAP (barra de status)
    """
    try:
        centro = pega_valor(linha, ["Centro"])
        dep_origem = pega_valor(linha, ["Deposito_Origem", "Depósito_Origem"])
        mat_origem = pega_valor(linha, ["Material_Origem"])

        mat_dest = pega_valor(linha, ["Material_Destino"], obrigatorio=False, padrao=mat_origem)
        dep_dest = pega_valor(linha, ["Deposito_Destino", "Depósito_Destino"], obrigatorio=False, padrao=dep_origem)

        qtd = pega_valor(linha, ["Quantidade"])

        lote_origem = pega_valor(linha, ["Lote_Origem"], obrigatorio=False, padrao="")
        lote_destino = pega_valor(linha, ["Lote_Destino"], obrigatorio=False, padrao="")

        # ------------------------
        # Cabeçalho (MB1B)
        # ------------------------
        checar_cancelamento(janela)
        session.findById("wnd[0]/tbar[0]/okcd").text = "/NMB1B"
        session.findById("wnd[0]").sendVKey(0)
        time.sleep(0.6)

        checar_cancelamento(janela)
        session.findById("wnd[0]/usr/txtMKPF-BKTXT").text = "Transferencia automatizada"
        session.findById("wnd[0]/usr/ctxtRM07M-BWARTWA").text = "309"
        session.findById("wnd[0]/usr/ctxtRM07M-WERKS").text = centro
        session.findById("wnd[0]/usr/ctxtRM07M-LGORT").text = dep_origem

        # Tenta preencher alguma referência/nota (se existir)
        if reference:
            try:
                checar_cancelamento(janela)
                session.findById("wnd[0]/usr/txtRM07M-MTSNR").text = reference
            except Exception:
                pass

        checar_cancelamento(janela)
        session.findById("wnd[0]").sendVKey(0)
        time.sleep(0.8)

        # Valida se houve erro no cabeçalho
        try:
            sbar = session.findById("wnd[0]/sbar")
            msg_tipo = getattr(sbar, "MessageType", "")
            msg_texto = sbar.Text
            if msg_tipo in ("E", "A"):
                return f"ERRO no cabecalho: {msg_texto}"
        except Exception:
            pass

        # ------------------------
        # Item
        # ------------------------
        checar_cancelamento(janela)
        session.findById("wnd[0]/usr/ctxtMSEGK-UMWRK").text = centro
        session.findById("wnd[0]/usr/ctxtMSEGK-UMLGO").text = dep_dest
        session.findById("wnd[0]/usr/ctxtMSEGK-UMMAT").text = mat_dest

        session.findById("wnd[0]/usr/sub:SAPMM07M:0421/ctxtMSEG-MATNR[0,7]").text = mat_origem
        session.findById("wnd[0]/usr/sub:SAPMM07M:0421/txtMSEG-ERFMG[0,26]").text = qtd

        if lote_origem:
            try:
                checar_cancelamento(janela)
                session.findById("wnd[0]/usr/sub:SAPMM07M:0421/ctxtMSEG-CHARG[0,53]").text = lote_origem
            except Exception:
                pass

        # Gravar
        checar_cancelamento(janela)
        session.findById("wnd[0]/tbar[0]/btn[11]").press()
        time.sleep(1)

        # Lote destino (se necessário)
        if lote_destino:
            try:
                checar_cancelamento(janela)
                session.findById("wnd[0]").sendVKey(0)
                time.sleep(0.5)
            except Exception:
                pass

            # fecha popup se existir
            try:
                checar_cancelamento(janela)
                popup = session.findById("wnd[1]")
                popup.close()
                time.sleep(0.5)
            except Exception:
                pass

            try:
                checar_cancelamento(janela)
                session.findById("wnd[0]/usr/ctxtMSEG-UMCHA").text = lote_destino
                session.findById("wnd[0]").sendVKey(0)
                time.sleep(0.8)
            except Exception:
                pass
        else:
            # se abriu popup, tenta fechar
            try:
                checar_cancelamento(janela)
                popup = session.findById("wnd[1]")
                popup.sendVKey(12)
                time.sleep(0.4)
            except Exception:
                pass

        # Mensagem final
        try:
            sbar = session.findById("wnd[0]/sbar")
            return sbar.Text
        except Exception:
            return "Concluido (nao foi possivel ler a barra de status)."

    except CanceladoPeloUsuario:
        raise
    except Exception as e:
        return f"ERRO geral: {str(e)}"


# ============================================================
# PROCESSAMENTO PRINCIPAL
# ============================================================

def processar():
    caminho_origem = selecionar_arquivo()
    df = carregar_planilha(caminho_origem)

    # Reference (se existir, usa por linha também)
    session = conectar_sap()
    janela = JanelaStatus()

    total = len(df)
    start_time = time.time()

    for idx, linha in df.iterrows():
        if janela.cancelado:
            break

        num = idx + 1
        perc = (num / total * 100) if total > 0 else 0

        tempo_decorrido = time.time() - start_time
        if num > 0 and total > 0:
            tempo_medio = tempo_decorrido / num
            restantes = total - num
            eta = tempo_medio * restantes
            eta_str = f"Estimativa de termino: ~{formatar_tempo(eta)}"
        else:
            eta_str = "Estimativa de termino: calculando..."

        reference = pega_valor(linha, ["Reference", "Chamado"], obrigatorio=False, padrao="")

        detalhes = (
            f"Centro: {linha.get('Centro')} | "
            f"Origem: {linha.get('Material_Origem')} ({linha.get('Deposito_Origem')}) | "
            f"Destino: {linha.get('Material_Destino')} ({linha.get('Deposito_Destino')}) | "
            f"Qtd: {linha.get('Quantidade')} | "
            f"Ref: {reference}"
        )

        janela.atualizar(
            texto_linha=f"Linha {num}/{total} ({perc:.1f}%)",
            texto_detalhes=detalhes,
            texto_status="Executando no SAP...",
            progresso=perc,
            tipo_status="info",
            texto_eta=eta_str
        )

        try:
            retorno = executar_movimento(session, linha, reference, janela)
            df.at[idx, "Observacao_RPA"] = retorno

            if isinstance(retorno, str) and "erro" in retorno.lower():
                df.at[idx, "Status_Execucao"] = "Erro"
                tipo_status = "erro"
            else:
                df.at[idx, "Status_Execucao"] = "Executado"
                tipo_status = "ok"

            # recalcula ETA pós execução
            tempo_decorrido = time.time() - start_time
            tempo_medio = tempo_decorrido / num
            restantes = total - num
            eta = tempo_medio * restantes
            eta_str = f"Estimativa de termino: ~{formatar_tempo(eta)}"

            janela.atualizar(
                texto_status=f"Retorno: {retorno}",
                progresso=perc,
                tipo_status=tipo_status,
                texto_eta=eta_str
            )

        except CanceladoPeloUsuario:
            df.at[idx, "Observacao_RPA"] = "Cancelado pelo usuario durante a execucao desta linha."
            df.at[idx, "Status_Execucao"] = "Cancelado"
            janela.atualizar(
                texto_status="Execucao cancelada pelo usuario.",
                progresso=(idx / total * 100) if total > 0 else 0,
                tipo_status="aviso",
                texto_eta="Estimativa de termino: cancelado."
            )
            break

        time.sleep(0.2)

    caminho_final = salvar_arquivo()
    df.to_excel(caminho_final, index=False)

    if janela.cancelado:
        janela.atualizar(
            texto_status="Processo cancelado. Arquivo salvo com progresso parcial.",
            tipo_status="aviso",
            progresso=(min(total, idx + 1) / total * 100) if total > 0 else 0,
            texto_eta="Estimativa de termino: cancelado."
        )
    else:
        janela.atualizar(
            texto_status="Processo concluido! Arquivo salvo com sucesso.",
            tipo_status="ok",
            progresso=100,
            texto_eta="Estimativa de termino: concluido."
        )


if __name__ == "__main__":
    processar()

