import os
import ctypes
import json
import tkinter as tk
from tkinter import filedialog
from tkinter import messagebox
from tkinter import ttk
from PIL import Image, ImageTk
from PyPDF2 import PdfMerger
import sys
import shutil
import time
try:
    import pythoncom  # type: ignore
except ImportError:
    pythoncom = None
try:
    from ttkthemes import ThemedStyle
    THEMES_AVAILABLE = True
except ImportError:
    THEMES_AVAILABLE = False
from tkinterdnd2 import DND_FILES, TkinterDnD

# Pastas fixas
PASTA_EXTRAS = 'pdfs_extras'
PASTA_GERADOS = 'pdfs_gerados'
ARQ_PERFIS = 'perfis_email.json'

# Função para resolver o caminho dos recursos (compatível com PyInstaller)
def resource_path(relative_path):
    try:
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.abspath(".")
    return os.path.join(base_path, relative_path)


def carregar_perfis_email():
    if not os.path.exists(ARQ_PERFIS):
        return []
    try:
        with open(ARQ_PERFIS, 'r', encoding='utf-8') as f:
            perfis = json.load(f)
            if isinstance(perfis, list):
                return perfis
    except Exception:
        pass
    return []


def salvar_perfis_email(perfis):
    try:
        with open(ARQ_PERFIS, 'w', encoding='utf-8') as f:
            json.dump(perfis, f, ensure_ascii=False, indent=2)
    except Exception as exc:
        messagebox.showerror('Erro', f'Não foi possível salvar os perfis: {exc}')

# Função para listar PDFs extras
def listar_pdfs_extras():
    if not os.path.exists(PASTA_EXTRAS):
        os.makedirs(PASTA_EXTRAS)
    return [f for f in os.listdir(PASTA_EXTRAS) if f.lower().endswith('.pdf')]

# Função para juntar PDFs
def juntar_pdfs(arquivos, pdf_extra, pos_extra, nome_final):
    merger = PdfMerger()
    arquivos_ordenados = arquivos.copy()
    if pdf_extra:
        caminho_extra = os.path.join(PASTA_EXTRAS, pdf_extra)
        if pos_extra == 'Início':
            arquivos_ordenados = [caminho_extra] + arquivos_ordenados
        elif pos_extra == 'Fim':
            arquivos_ordenados = arquivos_ordenados + [caminho_extra]
        else:  # Meio
            meio = len(arquivos_ordenados) // 2
            arquivos_ordenados = arquivos_ordenados[:meio] + [caminho_extra] + arquivos_ordenados[meio:]
    for pdf in arquivos_ordenados:
        merger.append(pdf)
    if not os.path.exists(PASTA_GERADOS):
        os.makedirs(PASTA_GERADOS)
    caminho_saida = os.path.join(PASTA_GERADOS, nome_final)
    merger.write(caminho_saida)
    merger.close()
    return caminho_saida

# ==========================
# Interface Protocolos (Planilha)
# ==========================

class PerfilEmailManager:
    def __init__(self, parent):
        self.parent = parent
        self.top = tk.Toplevel(parent)
        self.top.title('Perfis de E-mail')
        self.top.geometry('760x420')
        self.top.configure(bg='#f7f7fa')

        fonte_titulo = ('Segoe UI', 15, 'bold')
        fonte_normal = ('Segoe UI', 10)

        ttk.Label(self.top, text='Perfis para envio de protocolos', font=fonte_titulo).pack(pady=(10, 12))

        body = ttk.Frame(self.top)
        body.pack(fill='both', expand=True, padx=14, pady=10)

        left = ttk.Frame(body)
        left.pack(side='left', fill='y')

        ttk.Label(left, text='Perfis salvos:').pack(anchor='w')
        self.lista = tk.Listbox(left, width=28, height=12, font=fonte_normal)
        self.lista.pack(fill='y', pady=4)
        self.lista.bind('<<ListboxSelect>>', self._on_select)

        btns = ttk.Frame(left)
        btns.pack(pady=6)
        ttk.Button(btns, text='Novo', width=10, command=self._novo).pack(side='left', padx=2)
        ttk.Button(btns, text='Duplicar', width=10, command=self._duplicar).pack(side='left', padx=2)
        ttk.Button(btns, text='Excluir', width=10, command=self._excluir).pack(side='left', padx=2)

        right = ttk.Frame(body)
        right.pack(side='left', fill='both', expand=True, padx=(12, 0))

        form = ttk.Frame(right)
        form.pack(fill='both', expand=True)

        ttk.Label(form, text='Nome do perfil:').grid(row=0, column=0, sticky='w')
        self.var_nome = tk.StringVar()
        ttk.Entry(form, textvariable=self.var_nome, width=40).grid(row=0, column=1, sticky='ew', pady=2)

        ttk.Label(form, text='E-mails destino (separe por ;):').grid(row=1, column=0, sticky='w')
        self.var_para = tk.StringVar()
        ttk.Entry(form, textvariable=self.var_para).grid(row=1, column=1, sticky='ew', pady=2)

        ttk.Label(form, text='E-mails em cópia (separe por ;):').grid(row=2, column=0, sticky='w')
        self.var_cc = tk.StringVar()
        ttk.Entry(form, textvariable=self.var_cc).grid(row=2, column=1, sticky='ew', pady=2)

        ttk.Label(form, text='Mensagem (use {{TABELA}} onde a planilha deve aparecer):').grid(row=3, column=0, columnspan=2, sticky='w', pady=(10, 2))
        self.txt_mensagem = tk.Text(form, height=10, wrap='word')
        self.txt_mensagem.grid(row=4, column=0, columnspan=2, sticky='nsew')
        form.grid_columnconfigure(1, weight=1)
        form.grid_rowconfigure(4, weight=1)

        ttk.Button(right, text='Salvar perfil', command=self._salvar).pack(anchor='e', pady=(10, 0))

        self.perfis = carregar_perfis_email()
        self._carregar_lista()

    def _carregar_lista(self):
        self.lista.delete(0, tk.END)
        for perfil in self.perfis:
            self.lista.insert(tk.END, perfil.get('nome', 'Sem nome'))

    def _limpar_form(self):
        self.var_nome.set('')
        self.var_para.set('')
        self.var_cc.set('')
        self.txt_mensagem.delete('1.0', tk.END)

    def _on_select(self, _event=None):
        sel = self.lista.curselection()
        if not sel:
            return
        perfil = self.perfis[sel[0]]
        self.var_nome.set(perfil.get('nome', ''))
        self.var_para.set(perfil.get('para', ''))
        self.var_cc.set(perfil.get('cc', ''))
        self.txt_mensagem.delete('1.0', tk.END)
        self.txt_mensagem.insert('1.0', perfil.get('mensagem', ''))

    def _novo(self):
        self.lista.selection_clear(0, tk.END)
        self._limpar_form()

    def _duplicar(self):
        sel = self.lista.curselection()
        if not sel:
            messagebox.showinfo('Perfis', 'Selecione um perfil para duplicar.')
            return
        perfil = self.perfis[sel[0]].copy()
        perfil['nome'] = f"{perfil.get('nome', 'Perfil')} (cópia)"
        self.perfis.append(perfil)
        self._carregar_lista()
        self.lista.selection_clear(0, tk.END)
        self.lista.selection_set(tk.END)
        self._on_select()

    def _excluir(self):
        sel = self.lista.curselection()
        if not sel:
            messagebox.showinfo('Perfis', 'Selecione um perfil para excluir.')
            return
        if messagebox.askyesno('Confirmar', 'Deseja realmente excluir este perfil?'):
            self.perfis.pop(sel[0])
            salvar_perfis_email(self.perfis)
            self._carregar_lista()
            self._limpar_form()

    def _salvar(self):
        nome = self.var_nome.get().strip()
        if not nome:
            messagebox.showerror('Perfis', 'Informe um nome para o perfil.')
            return
        dados = {
            'nome': nome,
            'para': self.var_para.get().strip(),
            'cc': self.var_cc.get().strip(),
            'mensagem': self.txt_mensagem.get('1.0', tk.END).strip()
        }
        sel = self.lista.curselection()
        if sel:
            self.perfis[sel[0]] = dados
        else:
            self.perfis.append(dados)
            self.lista.selection_clear(0, tk.END)
            self.lista.selection_set(tk.END)
        salvar_perfis_email(self.perfis)
        self._carregar_lista()
        messagebox.showinfo('Perfis', 'Perfil salvo com sucesso.')


class ProtocolosWindow:
    COLUNAS = [
        'EMISSAO',
        'NOTA FISCAL/FATURA',
        'RQ PG/ADIAN',
        'FORNECEDOR',
        'TOTAL',
        'FORMA DE PAGAMENTO',
        'VENCIMENTO',
        'PROG PAGAMENTO',
        'OBS',
    ]

    def __init__(self, parent):
        self.parent = parent
        self.top = tk.Toplevel(parent)
        self.top.title('Protocolos - Planilha')
        self.top.geometry('1200x500')
        self.top.configure(bg='#f7f7fa')

        fonte_titulo = ('Segoe UI', 16, 'bold')
        fonte_normal = ('Segoe UI', 10)

        ttk.Label(self.top, text='PROTOCOLOS', font=fonte_titulo).pack(pady=(14, 8))

        container = ttk.Frame(self.top)
        container.pack(fill='both', expand=True, padx=16, pady=(0, 12))

        # Cabeçalho
        self.table_frame = ttk.Frame(container)
        self.table_frame.pack(fill='both', expand=True)

        for col_idx, titulo in enumerate(self.COLUNAS):
            lbl = ttk.Label(self.table_frame, text=titulo, anchor='center')
            lbl.grid(row=0, column=col_idx, padx=1, pady=2, sticky='nsew')

        for i in range(len(self.COLUNAS)):
            self.table_frame.grid_columnconfigure(i, weight=1, uniform='cols')

        self.rows = []
        self._add_row()  # 1 linha inicial

        # Ações
        actions = ttk.Frame(self.top)
        actions.pack(pady=(8, 14))

        ttk.Button(actions, text='Adicionar linha', command=self._add_row, width=18).pack(side='left', padx=4)
        ttk.Button(actions, text='Remover linha', command=self._remove_row, width=18).pack(side='left', padx=4)
        ttk.Button(actions, text='Copiar como HTML', command=self._copiar_html, width=18).pack(side='left', padx=4)
        ttk.Button(actions, text='Montar e-mail…', command=self._enviar_email, width=18).pack(side='left', padx=4)
        self.status = ttk.Label(self.top, text='', foreground='green')
        self.status.pack(pady=(0, 10))

    def _add_row(self):
        row_index = len(self.rows) + 1  # +1 por causa do cabeçalho
        entries_for_row = []
        for col_idx, _ in enumerate(self.COLUNAS):
            ent = ttk.Entry(self.table_frame)
            ent.grid(row=row_index, column=col_idx, padx=1, pady=1, sticky='nsew')
            entries_for_row.append(ent)
        self.rows.append(entries_for_row)

    def _remove_row(self):
        if len(self.rows) <= 1:
            for entry in self.rows[0]:
                entry.delete(0, tk.END)
            return
        ultimo = self.rows.pop()
        for entry in ultimo:
            entry.destroy()

    def _coletar_dados(self):
        dados = []
        for row_entries in self.rows:
            valores = [e.get().strip() for e in row_entries]
            dados.append(valores)
        return dados

    def _copiar_html(self):
        # Coleta dados
        dados = self._coletar_dados()

        html = self._gerar_html(dados)
        plain_text = "\n".join(['\t'.join(l) for l in dados])
        ok = self._copy_html_to_clipboard(html, plain_text)

        if ok:
            self.status.config(text='Copiado como HTML para a área de transferência.')
        else:
            self.status.config(text='Não foi possível copiar.', foreground='red')

    def _enviar_email(self):
        dados = self._coletar_dados()
        perfis = carregar_perfis_email()
        if not perfis:
            messagebox.showinfo('Perfis', 'Nenhum perfil cadastrado. Crie em "Criar perfis".')
            return
        dialogo = PerfilSelectionDialog(self.top, perfis)
        self.top.wait_window(dialogo.top)
        perfil_escolhido = dialogo.result
        if not perfil_escolhido:
            return

        # Seleciona quais PDFs devem ser anexados
        if not os.path.exists(PASTA_GERADOS):
            os.makedirs(PASTA_GERADOS)
        anexos = filedialog.askopenfilenames(
            parent=self.top,
            title='Selecione os PDFs a anexar',
            initialdir=os.path.abspath(PASTA_GERADOS),
            filetypes=[('PDFs', '*.pdf')]
        )
        if not anexos:
            messagebox.showinfo('E-mail', 'Nenhum PDF selecionado para anexar.')
            return

        html = self._gerar_html(dados)
        try:
            montar_email_com_outlook(perfil_escolhido, html, anexos)
            self.status.config(text='E-mail montado no Outlook. Verifique antes de enviar.', foreground='green')
        except Exception as exc:
            messagebox.showerror('E-mail', f'Não foi possível montar o e-mail: {exc}')

    def _gerar_html(self, dados):
        # Tabela com bordas e borda colapsada
        th_style = 'border:1px solid #000;padding:6px;background:#f0f0f0;text-align:center;font-weight:bold;'
        td_style = 'border:1px solid #000;padding:6px;'
        table_style = 'border-collapse:collapse;font-family:Segoe UI, Arial, sans-serif;font-size:12px;'

        thead_cells = ''.join(f'<th style="{th_style}">{self._escape(c)}</th>' for c in self.COLUNAS)
        thead = f'<thead><tr>{thead_cells}</tr></thead>'

        rows_html = []
        for row in dados:
            tds = ''.join(f'<td style="{td_style}">{self._escape(val)}</td>' for val in row)
            rows_html.append(f'<tr>{tds}</tr>')
        tbody = f'<tbody>{"".join(rows_html)}</tbody>'

        return f'<table border="1" style="{table_style}">{thead}{tbody}</table>'

    @staticmethod
    def _escape(text):
        return (text
                .replace('&', '&amp;')
                .replace('<', '&lt;')
                .replace('>', '&gt;')
                .replace('"', '&quot;')
                .replace("'", '&#39;'))

    def _copy_html_to_clipboard(self, html_fragment: str, plain_text: str) -> bool:
        try:
            # Tenta usar o formato CF_HTML do Windows para melhor compatibilidade
            return self._copy_as_cf_html(html_fragment, plain_text)
        except Exception:
            try:
                # Fallback: copia como texto simples
                self.top.clipboard_clear()
                self.top.clipboard_append(plain_text)
                return False
            except Exception:
                return False

    def _copy_as_cf_html(self, html_fragment: str, plain_text: str) -> bool:
        """Copia HTML usando o formato CF_HTML do Windows"""
        try:
            import win32clipboard
            import win32con
            
            # Formato CF_HTML
            cf_html = win32clipboard.RegisterClipboardFormat("HTML Format")
            
            # Monta o HTML completo
            html_content = f"""Version:0.9
StartHTML:00000097
EndHTML:{len(html_fragment) + 97:08d}
StartFragment:00000134
EndFragment:{len(html_fragment) + 134:08d}
<html>
<body>
<!--StartFragment-->{html_fragment}<!--EndFragment-->
</body>
</html>"""
            
            win32clipboard.OpenClipboard()
            win32clipboard.EmptyClipboard()
            win32clipboard.SetClipboardData(cf_html, html_content.encode('utf-8'))
            win32clipboard.SetClipboardData(win32con.CF_UNICODETEXT, plain_text)
            win32clipboard.CloseClipboard()
            return True
            
        except ImportError:
            # Se win32clipboard não estiver disponível, usa método alternativo
            return self._copy_as_alternative_html(html_fragment, plain_text)
        except Exception:
            return False

    def _copy_as_alternative_html(self, html_fragment: str, plain_text: str) -> bool:
        """Método alternativo usando ctypes (mais simples)"""
        try:
            # Tenta usar o método mais simples possível
            self.top.clipboard_clear()
            self.top.clipboard_append(html_fragment)
            return True
        except Exception:
            return False

class PDFJoinerApp:
    def __init__(self, root):
        self.root = root
        self.root.title('Juntar PDFs')
        self.root.geometry('710x630')
        self.root.configure(bg='#f7f7fa')
        self.pdfs_selecionados = []
        self.carregar_icones()
        self.setup_ui()

    def carregar_icones(self):
        self.icon_upload = ImageTk.PhotoImage(Image.open(resource_path(os.path.join('icones', 'upload.png'))).resize((22, 22)))
        self.icon_remover = ImageTk.PhotoImage(Image.open(resource_path(os.path.join('icones', 'remover.png'))).resize((22, 22)))
        self.icon_cima = ImageTk.PhotoImage(Image.open(resource_path(os.path.join('icones', 'seta_cima.png'))).resize((22, 22)))
        self.icon_baixo = ImageTk.PhotoImage(Image.open(resource_path(os.path.join('icones', 'seta_baixo.png'))).resize((22, 22)))
        self.icon_pasta = ImageTk.PhotoImage(Image.open(resource_path(os.path.join('icones', 'pasta.png'))).resize((20, 20)))
        # Novo ícone para visualizar PDF
        self.icon_visualizar = ImageTk.PhotoImage(Image.open(resource_path(os.path.join('icones', 'visualizar.png'))).resize((22, 22)))
        # Logo da aplicação (topo esquerdo)
        self.icon_logo = ImageTk.PhotoImage(Image.open(resource_path(os.path.join('icones', 'logo.png'))).resize((120, 40)))
        # Ícone para adicionar PDF extra (opcional)
        try:
            self.icon_add = ImageTk.PhotoImage(Image.open(resource_path(os.path.join('icones', 'add.png'))).resize((22, 22)))
        except Exception:
            self.icon_add = None

    def setup_ui(self):
        fonte_titulo = ('Segoe UI', 18, 'bold')
        fonte_normal = ('Segoe UI', 11)
        style = ttk.Style()
        style.theme_use('arc' if 'arc' in style.theme_names() else 'default')
        style.configure('TButton', font=fonte_normal, padding=6)
        style.configure('TLabel', font=fonte_normal, background='#f7f7fa')
        style.configure('TEntry', font=fonte_normal)
        style.configure('TCombobox', font=fonte_normal)
        style.configure('TListbox', font=fonte_normal)

        # Cabeçalho com logo centralizada
        header = ttk.Frame(self.root)
        header.pack(pady=(8, 4), padx=18, fill='x')
        ttk.Label(header, image=self.icon_logo).pack(anchor='center')

        # Título centralizado
        ttk.Label(self.root, text='JUNTAR PDFs', font=fonte_titulo, anchor='center').pack(pady=(6, 12))
        
        # Botão para abrir interface de Protocolos
        frame_protocolos = ttk.Frame(self.root)
        frame_protocolos.pack(pady=(0, 10))
        ttk.Button(frame_protocolos, text='Abrir Protocolos (Planilha)', width=26, command=self.abrir_protocolos, style='TButton').pack(side='left', padx=4)
        ttk.Button(frame_protocolos, text='Criar perfis', width=12, command=self.abrir_perfis, style='TButton').pack(side='left', padx=4)
        
        # Lista de PDFs
        frame_lista = ttk.Frame(self.root)
        frame_lista.pack(pady=(0, 10), padx=18, fill='x')
        self.listbox = tk.Listbox(frame_lista, width=60, height=10, selectmode=tk.SINGLE, font=fonte_normal, bd=0, highlightthickness=1, relief='flat', bg='#fff', fg='#222')
        self.listbox.pack(side=tk.LEFT, padx=(0, 5), fill='x', expand=True)
        try:
            self.listbox.drop_target_register(DND_FILES)
            self.listbox.dnd_bind('<<Drop>>', self.on_drop)
        except Exception:
            # Caso TkinterDnD não esteja disponível, ignoramos silenciosamente
            pass
        scrollbar = ttk.Scrollbar(frame_lista, orient=tk.VERTICAL, command=self.listbox.yview)
        scrollbar.pack(side=tk.LEFT, fill=tk.Y)
        self.listbox.config(yscrollcommand=scrollbar.set)
        # Botões de manipulação (uma linha horizontal)
        frame_botoes = ttk.Frame(self.root)
        frame_botoes.pack(pady=(0, 10), padx=18)
        ttk.Button(frame_botoes, image=self.icon_upload, width=36, command=self.adicionar_pdf, style='TButton').pack(side=tk.LEFT, padx=4)
        ttk.Button(frame_botoes, image=self.icon_remover, width=36, command=self.remover_pdf, style='TButton').pack(side=tk.LEFT, padx=4)
        ttk.Button(frame_botoes, image=self.icon_cima, width=36, command=self.subir_pdf, style='TButton').pack(side=tk.LEFT, padx=4)
        ttk.Button(frame_botoes, image=self.icon_baixo, width=36, command=self.descer_pdf, style='TButton').pack(side=tk.LEFT, padx=4)
        ttk.Button(frame_botoes, image=self.icon_visualizar, width=36, command=self.visualizar_pdf, style='TButton').pack(side=tk.LEFT, padx=4)
        # PDF extra e posição
        frame_extra = ttk.Frame(self.root)
        frame_extra.pack(pady=(10, 5), padx=18, fill='x')
        ttk.Label(frame_extra, text='PDF extra:').grid(row=0, column=0, sticky='w', padx=(0, 6), pady=2)
        self.combo_extra = ttk.Combobox(frame_extra, values=listar_pdfs_extras(), state='readonly', width=30, font=fonte_normal)
        self.combo_extra.grid(row=0, column=1, sticky='w', padx=(0, 8), pady=2)
        if self.icon_add is not None:
            ttk.Button(frame_extra, image=self.icon_add, width=36, command=self.adicionar_pdf_extra, style='TButton').grid(row=0, column=2, sticky='w', padx=(0, 8), pady=2)
        else:
            ttk.Button(frame_extra, text='+', width=3, command=self.adicionar_pdf_extra, style='TButton').grid(row=0, column=2, sticky='w', padx=(0, 8), pady=2)
        ttk.Label(frame_extra, text='Posição:').grid(row=0, column=3, sticky='w', padx=(0, 6), pady=2)
        self.combo_pos = ttk.Combobox(frame_extra, values=['Início', 'Meio', 'Fim'], state='readonly', width=10, font=fonte_normal)
        self.combo_pos.set('Fim')
        self.combo_pos.grid(row=0, column=4, sticky='w', pady=2)
        # Nome do arquivo final
        frame_nome = ttk.Frame(self.root)
        frame_nome.pack(pady=(10, 5), padx=18, fill='x')
        ttk.Label(frame_nome, text='Nome do arquivo final:').grid(row=0, column=0, sticky='w', padx=(0, 6), pady=2)
        self.entry_nome = ttk.Entry(frame_nome, width=40, font=fonte_normal)
        self.entry_nome.grid(row=0, column=1, sticky='w', padx=(0, 6), pady=2)
        ttk.Label(frame_nome, text='.pdf').grid(row=0, column=2, sticky='w', pady=2)
        # Botão juntar, abrir pasta e status
        frame_juntar = ttk.Frame(self.root)
        frame_juntar.pack(pady=(18, 5))
        ttk.Button(frame_juntar, text='Juntar e Salvar', width=18, command=self.juntar_e_salvar, style='TButton').pack(side=tk.LEFT, padx=4)
        ttk.Button(frame_juntar, image=self.icon_pasta, width=28, command=self.abrir_pasta_gerados, style='TButton').pack(side=tk.LEFT, padx=4)
        self.status_label = ttk.Label(self.root, text='', font=fonte_normal, foreground='green', anchor='w', background='#f7f7fa')
        self.status_label.pack(pady=(10, 5), padx=18, fill='x')
        # Atualizar lista de extras ao focar
        self.combo_extra.bind('<Button-1>', lambda e: self.atualizar_extras())

    def adicionar_pdf(self):
        arquivos = filedialog.askopenfilenames(title='Selecione PDFs', filetypes=[('PDFs', '*.pdf')])
        if arquivos:
            for arq in arquivos:
                if arq not in self.pdfs_selecionados:
                    self.pdfs_selecionados.append(arq)
            self.atualizar_lista()

    def adicionar_pdf_extra(self):
        arquivos = filedialog.askopenfilenames(title='Selecione PDFs para pasta extras', filetypes=[('PDFs', '*.pdf')])
        if arquivos:
            # Garantir que a pasta existe
            if not os.path.exists(PASTA_EXTRAS):
                os.makedirs(PASTA_EXTRAS)
            
            arquivos_adicionados = 0
            for arquivo in arquivos:
                nome_arquivo = os.path.basename(arquivo)
                destino = os.path.join(PASTA_EXTRAS, nome_arquivo)
                
                # Verificar se arquivo já existe
                if os.path.exists(destino):
                    # Adicionar número ao nome se já existir
                    base, ext = os.path.splitext(nome_arquivo)
                    contador = 1
                    while os.path.exists(destino):
                        novo_nome = f"{base}_{contador}{ext}"
                        destino = os.path.join(PASTA_EXTRAS, novo_nome)
                        contador += 1
                
                try:
                    # Copiar arquivo para pasta extras
                    shutil.copy2(arquivo, destino)
                    arquivos_adicionados += 1
                except Exception as e:
                    self.status_label.config(text=f'Erro ao copiar {nome_arquivo}: {e}', foreground='red')
                    return
            
            # Atualizar lista de extras
            self.atualizar_extras()
            
            if arquivos_adicionados > 0:
                self.status_label.config(text=f'{arquivos_adicionados} PDF(s) adicionado(s) à pasta extras!', foreground='green')
            else:
                self.status_label.config(text='Nenhum PDF foi adicionado.', foreground='orange')

    def remover_pdf(self):
        sel = self.listbox.curselection()
        if sel:
            idx = sel[0]
            self.pdfs_selecionados.pop(idx)
            self.atualizar_lista()

    def subir_pdf(self):
        sel = self.listbox.curselection()
        if sel:
            idx = sel[0]
            if idx > 0:
                self.pdfs_selecionados[idx], self.pdfs_selecionados[idx-1] = self.pdfs_selecionados[idx-1], self.pdfs_selecionados[idx]
                self.atualizar_lista()
                self.listbox.select_set(idx-1)

    def descer_pdf(self):
        sel = self.listbox.curselection()
        if sel:
            idx = sel[0]
            if idx < len(self.pdfs_selecionados)-1:
                self.pdfs_selecionados[idx], self.pdfs_selecionados[idx+1] = self.pdfs_selecionados[idx+1], self.pdfs_selecionados[idx]
                self.atualizar_lista()
                self.listbox.select_set(idx+1)

    def atualizar_lista(self):
        self.listbox.delete(0, tk.END)
        for p in self.pdfs_selecionados:
            self.listbox.insert(tk.END, os.path.basename(p))

    def atualizar_extras(self):
        self.combo_extra['values'] = listar_pdfs_extras()

    def juntar_e_salvar(self):
        if not self.pdfs_selecionados:
            self.status_label.config(text='Selecione ao menos um PDF!', foreground='red')
            return
        nome_final = self.entry_nome.get().strip() or 'PDF_JUNTADO'
        if not nome_final.lower().endswith('.pdf'):
            nome_final += '.pdf'
        pdf_extra = self.combo_extra.get()
        pos_extra = self.combo_pos.get()
        try:
            caminho = juntar_pdfs(self.pdfs_selecionados, pdf_extra, pos_extra, nome_final)
            self.status_label.config(text=f'Sucesso! PDF salvo em: {caminho}', foreground='green')
            self.pdfs_selecionados.clear()
            self.atualizar_lista()
            self.entry_nome.delete(0, tk.END)
            self.combo_extra.set('')  # Limpa o campo de PDF extra
        except Exception as e:
            self.status_label.config(text=f'Erro: {e}', foreground='red')

    def abrir_pasta_gerados(self):
        pasta = os.path.abspath(PASTA_GERADOS)
        if not os.path.exists(pasta):
            os.makedirs(pasta)
        os.startfile(pasta)

    def visualizar_pdf(self):
        sel = self.listbox.curselection()
        if sel:
            idx = sel[0]
            caminho_pdf = self.pdfs_selecionados[idx]
            try:
                os.startfile(caminho_pdf)
            except Exception as e:
                self.status_label.config(text=f'Erro ao abrir PDF: {e}', foreground='red')
        else:
            self.status_label.config(text='Selecione um PDF para visualizar.', foreground='red')

    def on_drop(self, event):
        arquivos = self.root.tk.splitlist(event.data)
        for arq in arquivos:
            if arq.lower().endswith('.pdf') and arq not in self.pdfs_selecionados:
                self.pdfs_selecionados.append(arq)
        self.atualizar_lista()

    def abrir_protocolos(self):
        # Abre uma nova janela para a interface de Protocolos
        ProtocolosWindow(self.root)

    def abrir_perfis(self):
        PerfilEmailManager(self.root)


class PerfilSelectionDialog:
    def __init__(self, parent, perfis):
        self.parent = parent
        self.perfis = perfis
        self.result = None

        self.top = tk.Toplevel(parent)
        self.top.title('Escolher perfil de e-mail')
        self.top.geometry('360x260')
        self.top.transient(parent)
        self.top.grab_set()

        ttk.Label(self.top, text='Selecione o perfil que deseja usar:').pack(pady=(12, 6))
        self.lista = tk.Listbox(self.top, height=10)
        self.lista.pack(fill='both', expand=True, padx=12)
        for perfil in perfis:
            self.lista.insert(tk.END, perfil.get('nome', 'Sem nome'))
        self.lista.bind('<Double-Button-1>', lambda _e: self._confirmar())

        botoes = ttk.Frame(self.top)
        botoes.pack(pady=8)
        ttk.Button(botoes, text='Confirmar', command=self._confirmar, width=12).pack(side='left', padx=4)
        ttk.Button(botoes, text='Cancelar', command=self._cancelar, width=12).pack(side='left', padx=4)

    def _confirmar(self):
        sel = self.lista.curselection()
        if not sel:
            messagebox.showinfo('Perfis', 'Selecione um perfil.')
            return
        self.result = self.perfis[sel[0]]
        self.top.destroy()

    def _cancelar(self):
        self.result = None
        self.top.destroy()


def montar_email_com_outlook(perfil, tabela_html, anexos=None):
    try:
        import win32com.client  # type: ignore
    except ImportError as exc:
        raise RuntimeError('Biblioteca win32com não está instalada.') from exc

    # Inicializa o COM corretamente (necessário para operações COM)
    if pythoncom is not None:
        try:
            # Tenta inicializar o COM
            pythoncom.CoInitialize()
        except Exception:
            # Se já foi inicializado ou ocorreu outro erro, tenta CoInitializeEx
            try:
                if hasattr(pythoncom, 'CoInitializeEx') and hasattr(pythoncom, 'COINIT_APARTMENTTHREADED'):
                    pythoncom.CoInitializeEx(pythoncom.COINIT_APARTMENTTHREADED)
            except Exception:
                # Se já está inicializado, continua normalmente
                pass

    outlook = None
    mail = None
    
    try:
        # Tenta conectar ao Outlook existente primeiro
        # Usa EnsureDispatch para garantir que os wrappers estejam atualizados
        try:
            outlook = win32com.client.gencache.EnsureDispatch('Outlook.Application')
        except Exception:
            # Se EnsureDispatch falhar, tenta Dispatch normal
            try:
                outlook = win32com.client.Dispatch('Outlook.Application')
            except Exception as e1:
                # Se falhar, tenta criar uma nova instância
                try:
                    outlook = win32com.client.DispatchEx('Outlook.Application')
                except Exception as e2:
                    raise RuntimeError(f'Não foi possível conectar ao Outlook. Certifique-se de que o Outlook está instalado e tente abrir o Outlook manualmente primeiro.') from e2
        
        # Verifica se o Outlook está disponível
        if outlook is None:
            raise RuntimeError('Não foi possível conectar ao Outlook. Certifique-se de que o Outlook está instalado e configurado.')
        
        # Verifica se o Outlook está respondendo
        try:
            _ = outlook.Name  # Testa se o objeto está acessível
        except Exception:
            raise RuntimeError('Outlook não está respondendo. Tente fechar e abrir o Outlook novamente.')
        
        # Tenta criar o item de e-mail (0 = olMailItem)
        # Usa uma constante se disponível, senão usa o valor numérico
        try:
            olMailItem = 0
            if hasattr(win32com.client.constants, 'olMailItem'):
                olMailItem = win32com.client.constants.olMailItem
            mail = outlook.CreateItem(olMailItem)
        except AttributeError as e:
            raise RuntimeError(f'Não foi possível criar o item de e-mail. O método CreateItem não está disponível: {e}') from e
        except Exception as e:
            error_detail = str(e)
            if 'CreateItem' in error_detail or 'CreateItem' in str(type(e)):
                raise RuntimeError(f'Erro ao criar item do Outlook: {error_detail}. Verifique se o Outlook está aberto e funcionando corretamente. Tente fechar e abrir o Outlook novamente.') from e
            raise RuntimeError(f'Erro ao criar item do Outlook: {error_detail}') from e
        
        if mail is None:
            raise RuntimeError('Não foi possível criar o item de e-mail no Outlook.')
            
    except RuntimeError:
        # Re-lança RuntimeError sem modificação
        raise
    except Exception as exc:
        error_msg = str(exc)
        if 'CreateItem' in error_msg:
            raise RuntimeError('Erro ao criar item do Outlook. Verifique se o Outlook está aberto e funcionando corretamente. Tente fechar e abrir o Outlook novamente.') from exc
        raise RuntimeError(f'Erro ao conectar ao Outlook: {error_msg}') from exc
    
    mail.To = perfil.get('para', '')
    mail.CC = perfil.get('cc', '')

    mensagem = perfil.get('mensagem', '').strip()
    mensagem = mensagem.replace('\n', '<br>') if mensagem else ''
    if '{{TABELA}}' in mensagem:
        corpo = mensagem.replace('{{TABELA}}', tabela_html)
    elif mensagem:
        corpo = f'{mensagem}<br><br>{tabela_html}'
    else:
        corpo = tabela_html

    # Abre o e-mail PRIMEIRO para que o Outlook insira a assinatura padrão
    # Isso é importante para múltiplos anexos funcionarem corretamente
    try:
        mail.Display()
        # Pequeno delay para garantir que o Outlook processou o Display
        time.sleep(0.1)
        assinatura_padrao = mail.HTMLBody or ''
    except Exception as exc:
        raise RuntimeError(f'Erro ao exibir e-mail no Outlook: {exc}') from exc

    # Adiciona os anexos DEPOIS de abrir o e-mail
    # Esta ordem funciona melhor com múltiplos arquivos
    if anexos:
        # Converte todos os caminhos para absolutos primeiro
        caminhos_absolutos = []
        for arquivo in anexos:
            caminho_absoluto = os.path.abspath(arquivo)
            if not os.path.exists(caminho_absoluto):
                raise FileNotFoundError(f'Arquivo não encontrado: {caminho_absoluto}')
            caminhos_absolutos.append(caminho_absoluto)
        
        # Adiciona os anexos um por um com tratamento de erro individual
        for caminho_absoluto in caminhos_absolutos:
            try:
                mail.Attachments.Add(caminho_absoluto)
                # Pequeno delay entre anexos para evitar problemas com múltiplos arquivos
                time.sleep(0.05)
            except Exception as exc:
                raise RuntimeError(f'Erro ao anexar arquivo {os.path.basename(caminho_absoluto)}: {exc}') from exc

    # Garante que o corpo customizado venha antes da assinatura existente
    mail.HTMLBody = f'{corpo}<br><br>{assinatura_padrao}'

if __name__ == '__main__':
    root = TkinterDnD.Tk()
    if THEMES_AVAILABLE:
        try:
            themed_style = ThemedStyle(root)
            themed_style.set_theme('arc')
        except Exception:
            pass
    app = PDFJoinerApp(root)
    root.mainloop()