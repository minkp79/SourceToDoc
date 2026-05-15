#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
SourceToDoc GUI - C++ 소스 분석 기반 SDD 문서 자동 생성 도구 (GUI 버전)
"""

import os
import sys
import threading
import queue
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from source_to_doc import run_generation

PLAN_DIR        = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'SourceToDoc_Plan')
DEFAULT_TEMPLATE = os.path.join(PLAN_DIR, 'sdd_template.docx')
DEFAULT_CSCI_EXCEL = os.path.join(PLAN_DIR, 'CSCI구조.xlsx')
DEFAULT_OUTPUT   = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'output')


class SourceToDocApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title('SourceToDoc - SDD 문서 생성기')
        self.resizable(True, True)
        self.minsize(720, 560)

        self._log_queue = queue.Queue()
        self._running = False

        self._build_ui()
        self._apply_defaults()
        self._poll_log()

    # ──────────────────────────────────────────────
    # UI 구성
    # ──────────────────────────────────────────────
    def _build_ui(self):
        self.configure(bg='#f0f0f0')
        root_frame = ttk.Frame(self, padding=16)
        root_frame.pack(fill='both', expand=True)

        ttk.Label(
            root_frame,
            text='SourceToDoc  ·  SDD 문서 자동 생성기',
            font=('맑은 고딕', 13, 'bold'),
        ).grid(row=0, column=0, columnspan=3, pady=(0, 14), sticky='w')

        fields = [
            ('CSCI 구조 파일 (xlsx):', 'csci_excel',  'file'),
            ('프로젝트 소스 폴더:',    'project_dir', 'dir'),
            ('출력 폴더:',             'output_dir',  'dir'),
            ('CSCI 이름:',             'csci_name',   'text'),
        ]

        self._vars = {}
        for idx, (label, key, kind) in enumerate(fields, start=1):
            ttk.Label(root_frame, text=label, anchor='e', width=22).grid(
                row=idx, column=0, padx=(0, 8), pady=5, sticky='e'
            )
            var = tk.StringVar()
            self._vars[key] = var
            ttk.Entry(root_frame, textvariable=var, width=55).grid(
                row=idx, column=1, pady=5, sticky='ew'
            )
            if kind in ('file', 'dir'):
                ttk.Button(
                    root_frame,
                    text='파일 찾기' if kind == 'file' else '폴더 찾기',
                    width=9,
                    command=lambda k=key, t=kind: self._browse(k, t),
                ).grid(row=idx, column=2, padx=(8, 0), pady=5)

        ttk.Separator(root_frame, orient='horizontal').grid(
            row=len(fields) + 1, column=0, columnspan=3, sticky='ew', pady=10
        )

        # ── 제약 사항 안내 ─────────────────────────
        info_frame = ttk.LabelFrame(root_frame, text=' 적용 규칙 ', padding=(8, 4))
        info_frame.grid(row=len(fields) + 2, column=0, columnspan=3,
                        sticky='ew', pady=(0, 8))
        rules = [
            '① CSCI 구조에 없거나 주석 누락 파일  →  Default 폴더에 저장',
            '② 파일이 없는 CSU도 폴더 구조 생성',
            '③ 각 CSU 폴더에  {CSU명}_CSU_{날짜}.docx  목록 문서 생성',
        ]
        for r in rules:
            ttk.Label(info_frame, text=r, foreground='#555').pack(anchor='w', pady=1)

        # ── 버튼 영역 ──────────────────────────────
        btn_frame = ttk.Frame(root_frame)
        btn_frame.grid(row=len(fields) + 3, column=0, columnspan=3, pady=(0, 8))

        self._btn_generate = ttk.Button(
            btn_frame, text='  ▶  생  성  ',
            command=self._on_generate,
        )
        self._btn_generate.pack(side='left', ipadx=14, ipady=5)

        ttk.Button(
            btn_frame, text='출력 폴더 열기',
            command=self._open_output_dir,
        ).pack(side='left', padx=(10, 0), ipadx=6, ipady=5)

        ttk.Button(
            btn_frame, text='로그 지우기',
            command=self._clear_log,
        ).pack(side='left', padx=(10, 0), ipadx=6, ipady=5)

        # ── 진행 표시줄 ────────────────────────────
        self._progress = ttk.Progressbar(root_frame, mode='indeterminate')
        self._progress.grid(
            row=len(fields) + 4, column=0, columnspan=3, sticky='ew', pady=(0, 6)
        )

        # ── 로그 창 ────────────────────────────────
        log_frame = ttk.LabelFrame(root_frame, text=' 실행 로그 ', padding=4)
        log_frame.grid(
            row=len(fields) + 5, column=0, columnspan=3,
            sticky='nsew', pady=(0, 0)
        )
        self._log_text = tk.Text(
            log_frame, height=12, state='disabled', wrap='word',
            font=('Consolas', 9),
            bg='#1e1e1e', fg='#d4d4d4',
            insertbackground='white', relief='flat',
        )
        sb = ttk.Scrollbar(log_frame, command=self._log_text.yview)
        self._log_text.configure(yscrollcommand=sb.set)
        self._log_text.pack(side='left', fill='both', expand=True)
        sb.pack(side='right', fill='y')

        self._log_text.tag_configure('info',    foreground='#9cdcfe')
        self._log_text.tag_configure('success', foreground='#4ec9b0')
        self._log_text.tag_configure('warn',    foreground='#dcdcaa')
        self._log_text.tag_configure('error',   foreground='#f44747')
        self._log_text.tag_configure('header',  foreground='#c586c0',
                                     font=('Consolas', 9, 'bold'))

        root_frame.columnconfigure(1, weight=1)
        root_frame.rowconfigure(len(fields) + 5, weight=1)

    def _apply_defaults(self):
        self._vars['csci_excel'].set(DEFAULT_CSCI_EXCEL)
        self._vars['output_dir'].set(DEFAULT_OUTPUT)

    # ──────────────────────────────────────────────
    # 이벤트
    # ──────────────────────────────────────────────
    def _browse(self, key, kind):
        if kind == 'file':
            path = filedialog.askopenfilename(
                title='CSCI 구조 파일 선택',
                filetypes=[('Excel 파일', '*.xlsx *.xls'), ('모든 파일', '*.*')],
            )
        else:
            path = filedialog.askdirectory(title='폴더 선택')
        if path:
            self._vars[key].set(path)

    def _on_generate(self):
        if self._running:
            return

        csci_excel  = self._vars['csci_excel'].get().strip()
        project_dir = self._vars['project_dir'].get().strip()
        output_dir  = self._vars['output_dir'].get().strip()
        csci_name   = self._vars['csci_name'].get().strip()

        if not csci_excel or not os.path.isfile(csci_excel):
            messagebox.showwarning('입력 오류', 'CSCI 구조 파일(xlsx)을 지정해 주세요.')
            return
        if not project_dir or not os.path.isdir(project_dir):
            messagebox.showwarning('입력 오류', '프로젝트 소스 폴더를 지정해 주세요.')
            return
        if not output_dir:
            messagebox.showwarning('입력 오류', '출력 폴더를 지정해 주세요.')
            return

        self._clear_log()
        self._running = True
        self._btn_generate.config(state='disabled')
        self._progress.start(12)

        threading.Thread(
            target=self._worker,
            args=(csci_excel, project_dir, output_dir, csci_name),
            daemon=True,
        ).start()

    def _worker(self, csci_excel, project_dir, output_dir, csci_name_override):
        try:
            result = run_generation(
                csci_excel=csci_excel,
                project_dir=project_dir,
                output_dir=output_dir,
                template_docx=DEFAULT_TEMPLATE,
                csci_name_override=csci_name_override,
                log_fn=lambda msg, tag='': self._log(msg, tag),
            )
            self._log('', '')
            self._log('━' * 52, 'header')
            n_gen = len(result['generated'])
            n_err = len(result['errors'])
            self._log(f'완료  —  생성: {n_gen}개 / 오류: {n_err}개', 'header')
            self._log('━' * 52, 'header')
            if n_gen:
                self._log(f'출력 위치: {output_dir}', 'success')
        except Exception as e:
            import traceback
            self._log(f'[치명적 오류] {e}', 'error')
            self._log(traceback.format_exc(), 'error')
        finally:
            self._log_queue.put(('__done__', None))

    def _open_output_dir(self):
        path = self._vars['output_dir'].get().strip()
        if path and os.path.isdir(path):
            os.startfile(path)
        else:
            messagebox.showinfo('알림', '출력 폴더가 없거나 아직 생성되지 않았습니다.')

    def _clear_log(self):
        self._log_text.config(state='normal')
        self._log_text.delete('1.0', 'end')
        self._log_text.config(state='disabled')

    # ──────────────────────────────────────────────
    # 로그 (스레드 안전)
    # ──────────────────────────────────────────────
    def _log(self, message, tag=''):
        self._log_queue.put((message, tag))

    def _poll_log(self):
        try:
            while True:
                msg, tag = self._log_queue.get_nowait()
                if msg == '__done__':
                    self._running = False
                    self._btn_generate.config(state='normal')
                    self._progress.stop()
                else:
                    self._log_text.config(state='normal')
                    if tag:
                        self._log_text.insert('end', msg + '\n', tag)
                    else:
                        self._log_text.insert('end', msg + '\n')
                    self._log_text.see('end')
                    self._log_text.config(state='disabled')
        except queue.Empty:
            pass
        self.after(80, self._poll_log)


if __name__ == '__main__':
    SourceToDocApp().mainloop()
