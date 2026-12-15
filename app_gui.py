from __future__ import annotations
import os
import sys
import re
import queue
import threading
import traceback
from datetime import date, datetime
from pathlib import Path
from contextlib import redirect_stdout
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import customtkinter as ctk
from tkcalendar import DateEntry
import app_cli as cli
import naver_news_crawler as crawler

class LogStream:
    def __init__(self, events): self.events = events
    def write(self, text):
        if text: self.events.put(('log', text))
        return len(text)
    def flush(self): pass

class NewsMonitor(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title('News Monitor | NAVER')
        self.geometry('1050x790')
        self.minsize(850, 700)
        self.events = queue.Queue()
        self.busy = False
        self.output = None
        self.base = Path(sys.executable if getattr(sys,'frozen',False) else __file__).resolve().parent
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(2, weight=1)
        header = ctk.CTkFrame(self, fg_color='transparent')
        header.grid(row=0,column=0,sticky='ew',padx=24,pady=(18,8))
        ctk.CTkLabel(header,text='News Monitor',font=('Malgun Gothic',28,'bold')).pack(side='left')
        self.theme = tk.BooleanVar(value=False)
        ctk.CTkSwitch(header,text='다크 모드',command=lambda: ctk.set_appearance_mode('dark' if self.theme.get() else 'light'),variable=self.theme).pack(side='right')
        self.form = ctk.CTkFrame(self)
        self.form.grid(row=1,column=0,sticky='ew',padx=24,pady=8)
        self.form.grid_columnconfigure(1,weight=1)
        self.controls=[]
        def label(row,text): ctk.CTkLabel(self.form,text=text,anchor='w').grid(row=row,column=0,sticky='w',padx=16,pady=7)
        def entry(row,text,default=''):
            label(row,text); w=ctk.CTkEntry(self.form); w.grid(row=row,column=1,sticky='ew',padx=16,pady=7); w.insert(0,default); self.controls.append(w); return w
        self.keywords=entry(0,'검색 키워드')
        label(1,'검색 기간')
        self.mode=ctk.CTkSegmentedButton(self.form,values=['최근 1일','하루','기간 지정'],command=self.change_mode)
        self.mode.grid(row=1,column=1,sticky='ew',padx=16,pady=7); self.mode.set('최근 1일'); self.controls.append(self.mode)
        label(2,'시작일 / 종료일')
        dates=ctk.CTkFrame(self.form,fg_color='transparent'); dates.grid(row=2,column=1,sticky='w',padx=16,pady=7)
        self.start=DateEntry(dates,date_pattern='yyyy-mm-dd',width=15); self.start.pack(side='left',padx=(0,12))
        self.end=DateEntry(dates,date_pattern='yyyy-mm-dd',width=15); self.end.pack(side='left')
        label(3,'정렬 방식')
        self.sort=ctk.CTkSegmentedButton(self.form,values=list(cli.SORT_OPTIONS.values())); self.sort.grid(row=3,column=1,sticky='ew',padx=16,pady=7); self.sort.set('오래된순'); self.controls.append(self.sort)
        self.exclude=entry(4,'제목 제외어')
        self.pages=entry(5,'날짜별 최대 페이지',str(cli.DEFAULT_MAX_PAGES_PER_PERIOD))
        label(6,'저장 경로')
        dest=ctk.CTkFrame(self.form,fg_color='transparent'); dest.grid(row=6,column=1,sticky='ew',padx=16,pady=7); dest.grid_columnconfigure(0,weight=1)
        self.path=ctk.CTkEntry(dest,placeholder_text='비워두면 output 폴더에 자동 저장'); self.path.grid(row=0,column=0,sticky='ew',padx=(0,8)); self.controls.append(self.path)
        self.browse=ctk.CTkButton(dest,text='찾아보기',width=90,command=self.choose_path); self.browse.grid(row=0,column=1); self.controls.append(self.browse)
        panel=ctk.CTkFrame(self); panel.grid(row=2,column=0,sticky='nsew',padx=24,pady=8); panel.grid_columnconfigure(0,weight=1); panel.grid_rowconfigure(3,weight=1)
        self.status=ctk.CTkLabel(panel,text='대기 중',anchor='w',font=('Malgun Gothic',16,'bold')); self.status.grid(row=0,column=0,sticky='ew',padx=16,pady=(12,4))
        self.count=ctk.CTkLabel(panel,text='수집 기사 0건',anchor='w'); self.count.grid(row=1,column=0,sticky='ew',padx=16)
        self.progress=ctk.CTkProgressBar(panel,mode='indeterminate'); self.progress.grid(row=2,column=0,sticky='ew',padx=16,pady=8); self.progress.set(0)
        self.log=ctk.CTkTextbox(panel,font=('Consolas',12),wrap='word'); self.log.grid(row=3,column=0,sticky='nsew',padx=16,pady=(0,12)); self.log.configure(state='disabled')
        bottom=ctk.CTkFrame(self,fg_color='transparent'); bottom.grid(row=3,column=0,sticky='ew',padx=24,pady=(4,18))
        self.go=ctk.CTkButton(bottom,text='뉴스 수집 시작',height=42,command=self.begin); self.go.pack(side='left',fill='x',expand=True,padx=(0,8))
        self.open=ctk.CTkButton(bottom,text='결과 파일 열기',height=42,state='disabled',command=self.open_file); self.open.pack(side='left',padx=8)
        self.folder=ctk.CTkButton(bottom,text='결과 폴더',height=42,command=self.open_folder); self.folder.pack(side='left',padx=(8,0))
        self.change_mode(); self.protocol('WM_DELETE_WINDOW',self.close); self.after(100,self.poll)
    def change_mode(self,*args):
        mode=self.mode.get(); self.start.configure(state='disabled' if self.busy or mode=='최근 1일' else 'normal'); self.end.configure(state='normal' if not self.busy and mode=='기간 지정' else 'disabled')
    def choose_path(self):
        p=filedialog.asksaveasfilename(defaultextension='.xlsx',filetypes=[('Excel','*.xlsx')]);
        if p: self.path.delete(0,'end'); self.path.insert(0,p)
    def begin(self):
        if self.busy: return
        try:
            keys=cli.parse_keywords(self.keywords.get()); words=cli.parse_exclude_words(self.exclude.get()); pages=int(self.pages.get())
            if pages<1: raise ValueError('최대 페이지는 1 이상이어야 합니다.')
            sort=next(k for k,v in cli.SORT_OPTIONS.items() if v==self.sort.get())
            mode='last_1_day' if self.mode.get()=='최근 1일' else 'daily'
            a=b=''; label='최근_1일'
            if mode=='daily':
                a=self.start.get_date().isoformat(); b=self.end.get_date().isoformat() if self.mode.get()=='기간 지정' else a
                a,b=sorted((a,b)); label=a if a==b else f'{a}_to_{b}'
            raw=self.path.get().strip()
            out=Path(raw).with_suffix('.xlsx') if raw else self.base/'output'/f'naver_news_{cli.safe_filename("_".join(keys))}_{label}_{cli.SORT_OPTIONS[sort]}_{datetime.now():%Y%m%d_%H%M%S}.xlsx'
            if out.exists() and not messagebox.askyesno('덮어쓰기',f'{out}\n기존 파일을 덮어쓸까요?'): return
        except Exception as exc: messagebox.showerror('입력 오류',str(exc)); return
        self.busy=True; self.output=None; self.total=0; self.tail=''; self.warning=False
        for w in self.controls: w.configure(state='disabled')
        self.change_mode(); self.go.configure(state='disabled'); self.open.configure(state='disabled'); self.status.configure(text='수집 중'); self.count.configure(text='수집 기사 0건'); self.progress.start()
        self.log.configure(state='normal'); self.log.delete('1.0','end'); self.log.configure(state='disabled')
        threading.Thread(target=self.worker,args=(keys,mode,a,b,sort,pages,words,out),daemon=True).start()
    def worker(self,keys,mode,a,b,sort,pages,words,out):
        try:
            with redirect_stdout(LogStream(self.events)):
                print('API:',crawler.MORE_API_URL)
                raw=cli.run_crawling(keys,mode,a,b,sort,pages)
                kept,excluded=cli.split_excluded_articles(raw,words)
                cli.save_to_excel(kept,out)
                cli.append_exclusion_sheets(out,excluded,words,len(raw),len(kept))
                cli.print_exclusion_summary(raw,kept,excluded,words)
                cli.print_summary(kept)
            self.events.put(('done',(out,len(raw),len(kept),len(excluded))))
        except Exception: self.events.put(('error',traceback.format_exc()))
    def append(self,text):
        self.log.configure(state='normal'); self.log.insert('end',text); self.log.see('end'); self.log.configure(state='disabled')
    def poll(self):
        for _ in range(300):
            try: kind,value=self.events.get_nowait()
            except queue.Empty: break
            if kind=='log':
                self.append(value); self.tail+=value
                while '\n' in self.tail:
                    line,self.tail=self.tail.split('\n',1)
                    m=re.search(r'신규=(\d+)건',line)
                    if m: self.total+=int(m.group(1)); self.count.configure(text=f'수집 기사 {self.total}건 (키워드 간 중복 제거 전)')
                    if '파싱/요청 실패' in line: self.warning=True
            else:
                self.busy=False; self.progress.stop(); self.progress.set(0)
                for w in self.controls: w.configure(state='normal')
                self.change_mode(); self.go.configure(state='normal')
                if kind=='done':
                    self.output,raw,kept,excluded=value; self.progress.set(1); self.open.configure(state='normal'); self.status.configure(text='저장 완료 · 수집 오류 로그 확인' if self.warning else '저장 완료'); self.count.configure(text=f'중복 제거 후 {raw}건 | 제외 {excluded}건 | 최종 {kept}건')
                else: self.append(value); self.status.configure(text='오류 발생'); messagebox.showerror('수집 오류','실시간 로그를 확인하세요.')
        self.after(100,self.poll)
    def open_file(self):
        if self.output: self.launch(self.output)
    def open_folder(self):
        p=self.output.parent if self.output else self.base/'output'; p.mkdir(parents=True,exist_ok=True); self.launch(p)
    def launch(self,p):
        try: os.startfile(str(p.resolve()))
        except Exception as exc: messagebox.showerror('열기 실패',str(exc))
    def close(self):
        if self.busy: messagebox.showinfo('수집 중','현재 수집이 끝난 후 창을 닫아 주세요.'); return
        self.destroy()

if __name__=='__main__':
    ctk.set_appearance_mode('light')
    ctk.set_default_color_theme('blue')
    NewsMonitor().mainloop()
