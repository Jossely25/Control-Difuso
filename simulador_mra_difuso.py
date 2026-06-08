"""
Sistema MRA — Control Difuso Mamdani
Diseño profesional — CECAR Sistemas Dinámicos
"""
import tkinter as tk
from tkinter import messagebox
import math, os, datetime, threading
from collections import deque

LABELS = ['NB','N','Z','P','PB']
RULES  = [
    [4,4,3,3,2],
    [4,3,3,2,1],
    [3,3,2,1,1],
    [3,2,1,1,0],
    [2,1,1,0,0],
]
RULE_NAMES = ['NB','N','Z','P','PB']

# ════════════════════════════════════════════════
class FuzzyMRAController:
    def __init__(self):
        self.R_e=4.0; self.R_de=8.0; self.R_F=30.0
        self.active=(-1,-1)
    def _tri(self,x,a,b,c):
        l=(x-a)/(b-a) if b!=a else float(x>=b)
        r=(c-x)/(c-b) if c!=b else float(x<=b)
        return max(0.0,min(l,r))
    def _univ(self,R):
        h=R/2
        return[(-R,-R,-h),(-R,-h,0),(-h,0,h),(0,h,R),(h,R,R)]
    def _fuzz(self,v,R):
        v=max(-R,min(R,v))
        return[self._tri(v,a,b,c) for a,b,c in self._univ(R)]
    def infer(self,e,de):
        me=self._fuzz(e,self.R_e); md=self._fuzz(de,self.R_de)
        cF=list(reversed([b for _,b,_ in self._univ(self.R_F)]))
        num=den=0.0; best=(-1,-1); best_a=0
        for i in range(5):
            for j in range(5):
                a=min(me[i],md[j])
                if a>1e-9:
                    num+=a*cF[RULES[i][j]]; den+=a
                    if a>best_a: best_a=a; best=(i,j)
        self.active=best
        return 0.0 if den<1e-9 else max(-self.R_F,min(self.R_F,num/den))

# ════════════════════════════════════════════════
class MRASystem:
    DT=0.001
    def __init__(self,m=1.0,k=8.0,b=0.5,xd=1.0):
        self.m=m;self.k=k;self.b=b;self.xd=xd;self.reset()
    def reset(self):
        self.x=self.xd;self.v=0.0;self.t=0.0;self._pk=abs(self.xd)
    def step(self,F):
        a=(F-self.b*self.v-self.k*self.x)/self.m
        self.v+=a*self.DT;self.x+=self.v*self.DT;self.t+=self.DT
        if abs(self.x)>self._pk:self._pk=abs(self.x)
        return self.x,self.v,a
    def wn(self): return math.sqrt(max(self.k,1e-6)/max(self.m,1e-6))
    def zeta(self): return self.b/(2*math.sqrt(max(self.k*self.m,1e-6)))

# ════════════════════════════════════════════════
def exportar_excel(ht,hx_l,hx_c,hv,he,hF,m,k,b,xd,omega,zval):
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Font,PatternFill,Alignment,Border,Side
        from openpyxl.chart import LineChart,Reference
        from openpyxl.utils import get_column_letter
    except: return None,"pip install openpyxl"
    wb=Workbook()
    def fl(h): return PatternFill("solid",fgColor=h)
    th=Side(style='thin',color='BBBBBB')
    bo=Border(left=th,right=th,top=th,bottom=th)
    ct=Alignment(horizontal='center',vertical='center')
    ws=wb.active; ws.title='Parametros'
    T=2*math.pi/omega if omega>0 else 0
    z=zval
    Mp=0 if z>=1 else math.exp(-math.pi*z/math.sqrt(max(1-z**2,1e-9)))*100
    rows=[('Parámetro','Símbolo','Valor','Unidad'),
          ('Masa','m',f'{m:.4f}','kg'),
          ('Constante resorte','k',f'{k:.4f}','N/m'),
          ('Amortiguamiento','b',f'{b:.4f}','Ns/m'),
          ('Posición deseada','xd',f'{xd:.4f}','m'),
          ('Frec. natural','ωn',f'{omega:.4f}','rad/s'),
          ('Coef. amortiguamiento','ζ',f'{zval:.4f}','—'),
          ('Período natural','T',f'{T:.4f}','s'),
          ('Frecuencia','f',f'{1/T if T>0 else 0:.4f}','Hz'),
          ('Sobrepaso teórico','Mp',f'{Mp:.2f}','%'),
          ('Tipo respuesta','—','Subamortiguada' if zval<1 else 'Sobreamortiguada','—'),
          ('Puntos simulados','N',str(len(ht)),'—'),
          ('Generado','—',datetime.datetime.now().strftime('%Y-%m-%d %H:%M'),'—')]
    hf=['1F2D6B','2E4DB5','7B9ED9','C5D8F5']
    for r,row in enumerate(rows,1):
        for c,v in enumerate(row,1):
            cl=ws.cell(row=r,column=c,value=v);cl.border=bo;cl.alignment=ct
            if r==1:cl.font=Font(bold=True,color='FFFFFF');cl.fill=fl(hf[c-1])
            else:cl.fill=fl('EBF3FB' if r%2==0 else 'FFFFFF')
    for c in range(1,5):ws.column_dimensions[get_column_letter(c)].width=26
    wd=wb.create_sheet('Datos')
    cbs=['t (s)','x libre (m)','x FIS (m)','xd (m)','e=xd-x (m)','v (m/s)','F (N)']
    hc=['1F2D6B','1565C0','CC0000','007700','7B00CC','0033CC','E65C00']
    for c,(cb,col) in enumerate(zip(cbs,hc),1):
        cl=wd.cell(row=1,column=c,value=cb)
        cl.font=Font(bold=True,color='FFFFFF');cl.fill=fl(col)
        cl.alignment=ct;cl.border=bo
        wd.column_dimensions[get_column_letter(c)].width=16
    n=min(len(ht),len(hx_l),len(hx_c))
    for r in range(n):
        al=PatternFill("solid",fgColor='F0F4FF' if r%2==0 else 'FFFFFF')
        fila=[round(ht[r],4),round(hx_l[r],6),round(hx_c[r],6),
              round(xd,4),round(he[r],6),round(hv[r],6),round(hF[r],4)]
        for c,val in enumerate(fila,1):
            cl=wd.cell(row=r+2,column=c,value=val)
            cl.border=bo;cl.alignment=ct;cl.fill=al
    wd.freeze_panes='A2'
    wg=wb.create_sheet('Graficas')
    def mc(title,cols,colors,h=14):
        ch=LineChart();ch.title=title;ch.style=10
        ch.width=34;ch.height=h
        cats=Reference(wd,min_col=1,min_row=2,max_row=n+1)
        for ci,col in zip(cols,colors):
            d=Reference(wd,min_col=ci,min_row=1,max_row=n+1)
            ch.add_data(d,titles_from_data=True)
            s=ch.series[-1];s.graphicalProperties.line.solidFill=col
            s.graphicalProperties.line.width=20000
        ch.set_categories(cats);return ch
    wg.add_chart(mc('Posición: libre vs FIS vs setpoint [m]',
                    [2,3,4],['1565C0','CC0000','007700'],14),'A1')
    wg.add_chart(mc('Error e(t) = xd − x(t) [m]',[5],['7B00CC']),'A36')
    wg.add_chart(mc('Fuerza de control F(t) [N]',[7],['E65C00']),'A68')
    folder=os.path.join(os.path.expanduser('~'),'Desktop','MRA_Difuso')
    os.makedirs(folder,exist_ok=True)
    path=os.path.join(folder,f'MRA_{datetime.datetime.now():%Y%m%d_%H%M%S}.xlsx')
    wb.save(path);return path,None

# ════════════════════════════════════════════════
class App:
    W,H   = 1280,720
    CX=220; AY=70; EY=310; PPM=105.0
    # Geometría de cada gráfica: izquierda x0=510 (deja 60px para labels Y),
    # derecha x1=1240. Centro vertical de cada banda.
    GX0,GX1 = 510, 1240
    GYC     = [128, 280, 432]          # centro Y de cada gráfica
    GAMP    = 55                        # mitad altura útil
    TWIN    = 10.0                      # ventana 10 segundos visible
    SPT     = 100                       # pasos físicos por frame
    SDEFS   = {
        "m":( 30,100,230, 0.5, 8.0),
        "k":( 90,100,230, 1.0,20.0),
        "b":( 30,280,410, 0.0, 2.0),
        "xd":( 90,280,410, 0.3, 2.5),
    }
    SINIT={"m":1.0,"k":8.0,"b":0.5,"xd":1.0}
    MPTS=2000
    SC={"m":("#E65100","#FF6F00"),"k":("#1565C0","#0D47A1"),
        "b":("#2E7D32","#1B5E20"),"xd":("#AD1457","#880E4F")}

    def __init__(self,root):
        self.root=root
        self.root.title("MRA — Control Difuso Mamdani  |  CECAR")
        self.root.geometry(f"{self.W}x{self.H}")
        self.root.resizable(False,False)
        self.root.configure(bg="#FFF59D")
        self.fis=FuzzyMRAController()
        self.sys_l=MRASystem(); self.sys_c=MRASystem()
        self.running=False; self.dragged=None; self.lastF=0.0
        self.sv=dict(self.SINIT); self._exp=False
        # Historial sin maxlen — guardamos todo y mostramos ventana móvil
        self.ht=deque(maxlen=self.MPTS)
        self.hx_l=deque(maxlen=self.MPTS)
        self.hx_c=deque(maxlen=self.MPTS)
        self.hv=deque(maxlen=self.MPTS)
        self.he=deque(maxlen=self.MPTS)
        self.hF=deque(maxlen=self.MPTS)
        self.cv=tk.Canvas(self.root,width=self.W,height=self.H,
                          bg="#FFF59D",highlightthickness=0)
        self.cv.pack()
        self._build(); self._draw()
        self.cv.bind("<Button-1>",self._click)
        self.cv.bind("<B1-Motion>",self._drag)
        self.cv.bind("<ButtonRelease-1>",self._release)
        self.cv.bind("<Motion>",self._hover)
        self.root.after(20,self._tick)

    # ────────────────────────────────────────────
    def _rr(self,x1,y1,x2,y2,r,**kw):
        c=self.cv
        c.create_arc(x1,y1,x1+2*r,y1+2*r,start=90,extent=90,style="pieslice",**kw)
        c.create_arc(x2-2*r,y1,x2,y1+2*r,start=0,extent=90,style="pieslice",**kw)
        c.create_arc(x1,y2-2*r,x1+2*r,y2,start=180,extent=90,style="pieslice",**kw)
        c.create_arc(x2-2*r,y2-2*r,x2,y2,start=270,extent=90,style="pieslice",**kw)
        c.create_rectangle(x1+r,y1,x2-r,y2,**kw)
        c.create_rectangle(x1,y1+r,x2,y2-r,**kw)

    def _build(self):
        c=self.cv
        c.create_rectangle(0,0,self.W,44,fill="#1A3A5C",outline="")
        c.create_text(self.W//2,22,
            text="SISTEMA MASA-RESORTE-AMORTIGUADOR  —  CONTROL DIFUSO MAMDANI  |  CECAR",
            font=("Arial",13,"bold"),fill="#FFFFFF")

        # Panel animación
        self._rr(8,50,440,560,10,fill="#FFFDE7",outline="#1A3A5C",width=2)
        sx=self.CX
        segs=[(sx-85,62,sx+85,62),(sx-85,62,sx-85,520),
              (sx+85,62,sx+85,520),(sx-85,520,sx+85,520),
              (sx-85,520,sx-100,548),(sx+85,520,sx+100,548)]
        for x1,y1,x2,y2 in segs:
            c.create_line(x1,y1,x2,y2,fill="#546E7A",width=7,capstyle="round")
        for jx,jy in [(sx,62),(sx-85,62),(sx+85,62),(sx-85,520),(sx+85,520)]:
            c.create_oval(jx-6,jy-6,jx+6,jy+6,fill="#1565C0",outline="#000",width=1)
        c.create_line(sx-80,self.EY,sx+80,self.EY,fill="#9E9E9E",dash=(4,4),width=1)
        c.create_text(sx+88,self.EY,text="x=0",font=("Arial",8),fill="#616161",anchor="w")
        c.create_line(148,360,148,230,fill="#6A1B9A",width=2,arrow="last")
        c.create_text(138,228,text="Y",font=("Arial",11,"bold"),fill="#6A1B9A",anchor="e")

        # Sliders
        meta={"m":("m","kg","#E65100"),"k":("k","N/m","#1565C0"),
              "b":("b","Ns/m","#2E7D32"),"xd":("xd","m","#AD1457")}
        for nm,(xt,yt,yb,*_) in self.SDEFS.items():
            lbl,unit,col=meta[nm]
            c.create_line(xt,yt,xt,yb,fill=col,width=5,capstyle="round")
            c.create_text(xt,yt-18,text=lbl,font=("Arial",10,"bold"),fill=col)
            c.create_text(xt,yt-6, text=unit,font=("Arial",8),fill="#424242")

        # Tarjetas métricas
        metrics=[("x(t)","m","#C62828"),("e(t)","m","#6A1B9A"),
                 ("F(t)","N","#E65100"),("t","s","#1565C0")]
        for i,(lbl,unit,col) in enumerate(metrics):
            mx=14+i*107; my=566
            self._rr(mx,my,mx+100,my+52,5,fill="#FFFFFF",outline=col,width=2)
            c.create_text(mx+50,my+11,text=lbl,font=("Arial",10,"bold"),fill=col)
            c.create_text(mx+50,my+30,text="—",font=("Arial",13,"bold"),
                          fill="#212121",tags=f"met_{lbl}")
            c.create_text(mx+50,my+45,text=unit,font=("Arial",8),fill="#616161")

        self._rr(450,608,640,660,5,fill="#FFFFFF",outline="#1565C0",width=2)
        c.create_text(545,617,text="ωn",font=("Arial",10,"bold"),fill="#1565C0")
        c.create_text(545,632,text="—",font=("Arial",12,"bold"),
                      fill="#212121",tags="met_wn")
        c.create_text(545,646,text="ζ = —",font=("Arial",9),fill="#424242",tags="met_z")
        c.create_text(545,656,text="rad/s",font=("Arial",7),fill="#616161")

        c.create_text(228,628,text="",font=("Arial",9,"bold"),fill="#2E7D32",tags="met_sta")

        # Botones (5 botones más compactos)
        btns=[("▶ INICIO", "#2E7D32","#A5D6A7", 14,648, 98,684),
              ("⏸ PAUSA",  "#E65100","#FFCC80",104,648,184,684),
              ("↺ RESET",  "#C62828","#EF9A9A",190,648,268,684),
              ("EXCEL",    "#1565C0","#90CAF9",274,648,350,684),
              ("IMG PNG",  "#6A1B9A","#CE93D8",356,648,442,684)]
        for txt,col,bgc,x1,y1,x2,y2 in btns:
            self._rr(x1,y1,x2,y2,6,fill=bgc,outline=col,width=2)
            c.create_text((x1+x2)//2,(y1+y2)//2,text=txt,
                          font=("Arial",9,"bold"),fill=col)

        # ── PANEL GRÁFICAS ──────────────────────────────────────────────
        c.create_rectangle(450,44,self.W,595,fill="#FFFDE7",outline="")
        c.create_line(450,44,450,595,fill="#1A3A5C",width=2)

        # Configuración de cada gráfica con título y unidad
        self.GRAPHS=[
            {"yc":self.GYC[0], "title":"Posición x(t)  vs  setpoint xd","unit":"m",
             "color_title":"#1A3A5C",
             "tag":"g0"},
            {"yc":self.GYC[1], "title":"Error e(t) = xd − x(t)","unit":"m",
             "color_title":"#6A1B9A","tag":"g1"},
            {"yc":self.GYC[2], "title":"Fuerza de control F(t)  —  FIS Mamdani","unit":"N",
             "color_title":"#E65100","tag":"g2"},
        ]

        for g in self.GRAPHS:
            yc=g["yc"]
            y_top=yc-self.GAMP; y_bot=yc+self.GAMP
            # Fondo blanco
            c.create_rectangle(self.GX0,y_top,self.GX1,y_bot,fill="#FFFFFF",
                               outline="#9E9E9E",width=1)
            # Título arriba (centrado)
            c.create_text(self.GX0,y_top-13,
                          text=f"{g['title']}   [{g['unit']}]",
                          font=("Arial",10,"bold"),fill=g["color_title"],anchor="w")
            # Eje vertical (Y) — línea más oscura
            c.create_line(self.GX0,y_top,self.GX0,y_bot,fill="#424242",width=2)
            # Eje horizontal (X) — pasa por y=0 (centro)
            c.create_line(self.GX0,yc,self.GX1,yc,fill="#424242",width=2)
            # Flecha al final del eje X
            c.create_line(self.GX1-2,yc,self.GX1+8,yc,fill="#424242",width=2,arrow="last")
            c.create_text(self.GX1+18,yc,text="t [s]",
                          font=("Arial",9,"italic"),fill="#424242",anchor="w")
            # Etiqueta Y arriba
            c.create_text(self.GX0-8,y_top+4,text=g["unit"],
                          font=("Arial",9,"bold"),fill="#424242",anchor="ne")

            # Grilla menor (4 divisiones horizontales)
            for k in range(1,4):
                yy = y_top + k*(2*self.GAMP)/4
                if k!=2:  # la del centro ya es el eje X
                    c.create_line(self.GX0,yy,self.GX1,yy,
                                  fill="#E0E0E0",dash=(2,4),width=1)
            # Grilla menor vertical (10 divisiones)
            for k in range(1,11):
                xx = self.GX0 + k*(self.GX1-self.GX0)/10
                c.create_line(xx,y_top,xx,y_bot,fill="#E0E0E0",dash=(2,4),width=1)
                # Marcas en eje X (cada 2s)
                if k%2==0:
                    c.create_line(xx,yc-3,xx,yc+3,fill="#424242",width=1)

        # Tags para etiquetas de escala Y (se actualizan dinámicamente)
        for i,g in enumerate(self.GRAPHS):
            yc=g["yc"]; y_top=yc-self.GAMP; y_bot=yc+self.GAMP
            # Top (+max)
            c.create_text(self.GX0-6,y_top,text="",
                          font=("Arial",8),fill="#424242",anchor="e",
                          tags=f"ylab_top_{i}")
            # Bottom (-max)
            c.create_text(self.GX0-6,y_bot,text="",
                          font=("Arial",8),fill="#424242",anchor="e",
                          tags=f"ylab_bot_{i}")
            # Centro (0)
            c.create_text(self.GX0-6,yc,text="0",
                          font=("Arial",8,"bold"),fill="#424242",anchor="e")

        # Etiquetas eje X (segundos, cada 2s) — al pie de la última gráfica
        last_yc=self.GYC[2]; last_yb=last_yc+self.GAMP
        for k in range(0,11,2):
            xx=self.GX0+k*(self.GX1-self.GX0)/10
            c.create_text(xx,last_yb+10,text=f"t-{int(self.TWIN-k*self.TWIN/10)}",
                          font=("Arial",7),fill="#616161",tags=f"xlab_{k}")

        # Panel info inferior
        c.create_rectangle(450,595,self.W,720,fill="#FFFFFF",outline="#1A3A5C",width=1)
        # Boton de ayuda "? Explicar formulas"
        self._rr(self.W-170,682,self.W-12,710,5,fill="#E1BEE7",outline="#6A1B9A",width=2)
        c.create_text(self.W-91,696,text="?  Explicar formulas",
                      font=("Arial",9,"bold"),fill="#6A1B9A",tags="btn_help")
        infos=[
            ("m·ẍ + b·ẋ + k·x = F(t)","#212121",460,608),
            ("ωn=√(k/m)  ζ=b/(2√km)","#1565C0",460,623),
            ("e(t)=xd−x   F=FIS(e,ė)","#6A1B9A",460,638),
            ("x₀=xd  v₀=0  dt=0.001s","#2E7D32",460,653),
        ]
        for txt,col,ex,ey in infos:
            c.create_text(ex,ey,text=txt,anchor="w",font=("Arial",9,"bold"),fill=col)
        # Leyenda
        leyenda=[("#1565C0","x libre (F=0)"),("#C62828","x FIS Mamdani"),
                 ("#2E7D32","setpoint xd"),("#6A1B9A","error e(t)"),("#E65100","fuerza F(t)")]
        for i,(col,lbl) in enumerate(leyenda):
            lx=640+i*120; ly=613
            c.create_rectangle(lx,ly,lx+18,ly+11,fill=col,outline="#424242",width=1)
            c.create_text(lx+22,ly+5,text=lbl,anchor="w",
                          font=("Arial",9),fill="#212121")
        c.create_text(640,640,text="25 reglas Mamdani · AND=mín · Defuzz=centroide · Python puro",
                      anchor="w",font=("Arial",9),fill="#424242")
        c.create_text(640,655,text="NB·N·Z·P·PB triangulares · e∈[−4,4]m · Δe∈[−8,8]m/s · F∈[−30,30]N",
                      anchor="w",font=("Arial",9),fill="#424242")
        self.id_exp=c.create_text(900,675,text="",font=("Arial",9,"bold"),fill="#2E7D32")

        # ── ELEMENTOS DINÁMICOS ─────────────────────────────────────────
        # Resorte zigzag
        self.sp_lines=[c.create_line(0,0,1,1,fill="#1565C0",width=2) for _ in range(30)]
        self.sp_top=c.create_line(0,0,1,1,fill="#1565C0",width=2)
        self.sp_bot=c.create_line(0,0,1,1,fill="#1565C0",width=2)
        # Amortiguador
        self.damp_body=c.create_rectangle(0,0,1,1,fill="#FFFFFF",outline="#424242",width=2)
        self.damp_rod =c.create_line(0,0,1,1,fill="#424242",width=4)
        self.damp_pist=c.create_rectangle(0,0,1,1,fill="#9E9E9E",outline="#424242",width=1)
        self.damp_hat =[c.create_line(0,0,1,1,fill="#9E9E9E",width=1) for _ in range(5)]
        # Masa
        self.mass_body=c.create_oval(0,0,1,1,fill="#D32F2F",outline="#212121",width=2)
        self.mass_hi  =c.create_oval(0,0,1,1,fill="#FFCDD2",outline="")
        self.mass_lbl =c.create_text(0,0,text="m",font=("Arial",10,"bold"),fill="white")
        # Setpoint
        self.xd_line=c.create_line(0,0,1,1,fill="#2E7D32",dash=(8,4),width=2)
        self.xd_lbl =c.create_text(0,0,text="xd",font=("Arial",10,"bold"),fill="#2E7D32")
        # Flecha F
        self.F_arr=c.create_line(0,0,1,1,fill="#E65100",width=3,
                                  arrow="last",arrowshape=(12,14,6))
        self.F_lbl=c.create_text(0,0,text="F",font=("Arial",11,"bold"),fill="#E65100")
        # Handles sliders
        self.hdl={}
        for nm,(col_t,col_h) in self.SC.items():
            self.hdl[nm]=c.create_oval(0,0,1,1,fill=col_h,outline="#212121",width=2)
        self.slv={}
        meta2={"m":"#E65100","k":"#1565C0","b":"#2E7D32","xd":"#AD1457"}
        for nm,(xt,yt,*_) in self.SDEFS.items():
            self.slv[nm]=c.create_text(xt,yt-32,text="",
                font=("Arial",11,"bold"),fill=meta2[nm])

        # ── LÍNEAS DE GRÁFICAS (continuas, no puntos) ────────────────────
        # Cada línea es un solo objeto Canvas que actualiza todos sus puntos
        self.line_xl = c.create_line(0,0,0,0,fill="#1565C0",width=2,smooth=False)
        self.line_xc = c.create_line(0,0,0,0,fill="#C62828",width=2,smooth=False)
        self.line_xd = c.create_line(0,0,0,0,fill="#2E7D32",dash=(6,3),width=2)
        self.line_e  = c.create_line(0,0,0,0,fill="#6A1B9A",width=2,smooth=False)
        self.line_F  = c.create_line(0,0,0,0,fill="#E65100",width=2,smooth=False)

    # ────────────────────────────────────────────
    def _draw_spring(self,cx,y_top,y_bot):
        seg_straight=12
        y_coil_top=y_top+seg_straight
        y_coil_bot=y_bot-seg_straight
        amp=16; n_coils=10
        self.cv.coords(self.sp_top,cx,y_top,cx,y_coil_top)
        self.cv.coords(self.sp_bot,cx,y_coil_bot,cx,y_bot)
        n_seg=n_coils*2
        total_h=max(y_coil_bot-y_coil_top,1)
        for idx,ln in enumerate(self.sp_lines):
            if idx>=n_seg:
                self.cv.coords(ln,cx,y_coil_top,cx,y_coil_top)
                continue
            t0=idx/n_seg; t1=(idx+1)/n_seg
            y0=y_coil_top+t0*total_h; y1=y_coil_top+t1*total_h
            x0=cx+(amp if idx%2==0 else -amp)
            x1=cx+(-amp if idx%2==0 else amp)
            self.cv.coords(ln,x0,y0,x1,y1)

    def _draw_damper(self,cx,y_top):
        dx=46; bw=14; bh=36
        bx1=cx+dx-bw//2; bx2=cx+dx+bw//2
        by1=self.AY+20; by2=by1+bh
        self.cv.coords(self.damp_body,bx1,by1,bx2,by2)
        self.cv.coords(self.damp_pist,bx1+2,by2-6,bx2-2,by2)
        self.cv.coords(self.damp_rod,cx+dx,by2,cx+dx,y_top)
        for i,h in enumerate(self.damp_hat):
            hy=by1+5+i*6
            if hy<by2-4:
                self.cv.coords(h,bx1+3,hy,bx2-3,hy)
                self.cv.itemconfig(h,state="normal")
            else:
                self.cv.itemconfig(h,state="hidden")

    def _update_metrics(self):
        c=self.cv; sc=self.sys_c; sv=self.sv
        e=sv["xd"]-sc.x; wn=sc.wn(); z=sc.zeta()
        vals={"x(t)":f"{sc.x:+.3f}","e(t)":f"{e:+.3f}",
              "F(t)":f"{self.lastF:+.1f}","t":f"{sc.t:.2f}"}
        for lbl,val in vals.items():
            c.itemconfig(f"met_{lbl}",text=val)
        c.itemconfig("met_wn",text=f"{wn:.3f}")
        c.itemconfig("met_z",text=f"ζ = {z:.4f}")
        conv=abs(e)<0.05 and abs(sc.v)<0.05 and sc.t>1
        c.itemconfig("met_sta",
            text="✔ CONVERGIDO — FIS alcanzó xd" if conv else "~ Controlando hacia setpoint...",
            fill="#2E7D32" if conv else "#C62828")

    def _time_to_px(self,t,t_now):
        """Convierte tiempo absoluto a píxel X. Ventana móvil de TWIN segundos."""
        # t más viejo (t_now - TWIN) → GX0
        # t más nuevo (t_now)         → GX1
        if t < t_now - self.TWIN: return None
        frac = (t - (t_now - self.TWIN)) / self.TWIN
        return self.GX0 + frac * (self.GX1 - self.GX0)

    def _val_to_py(self,val,yc,vmax):
        """Convierte valor a píxel Y. yc=centro, vmax=valor que toca el borde."""
        return yc - (val/vmax)*self.GAMP

    def _draw_graphs(self):
        """Dibuja las 3 gráficas con líneas continuas."""
        c=self.cv; sc=self.sys_c; sv=self.sv
        n=len(self.ht)
        if n<2:
            for ln in (self.line_xl,self.line_xc,self.line_xd,self.line_e,self.line_F):
                c.coords(ln,0,0,0,0)
            return
        t_now=sc.t

        # Escalas dinámicas con padding 20%
        max_x = max(max(abs(v) for v in self.hx_l) if self.hx_l else 0,
                    max(abs(v) for v in self.hx_c) if self.hx_c else 0,
                    abs(sv["xd"]))
        max_x = max(max_x*1.2, 0.5)
        max_e = max((abs(v) for v in self.he), default=0.5)
        max_e = max(max_e*1.2, 0.2)
        max_F = max((abs(v) for v in self.hF), default=1.0)
        max_F = max(max_F*1.2, 5.0)

        # Actualizar etiquetas de escala Y
        c.itemconfig("ylab_top_0",text=f"+{max_x:.1f}")
        c.itemconfig("ylab_bot_0",text=f"−{max_x:.1f}")
        c.itemconfig("ylab_top_1",text=f"+{max_e:.2f}")
        c.itemconfig("ylab_bot_1",text=f"−{max_e:.2f}")
        c.itemconfig("ylab_top_2",text=f"+{max_F:.0f}")
        c.itemconfig("ylab_bot_2",text=f"−{max_F:.0f}")

        # Construir polilíneas
        pts_xl=[]; pts_xc=[]; pts_e=[]; pts_F=[]
        for i in range(n):
            t=self.ht[i]
            px=self._time_to_px(t,t_now)
            if px is None: continue
            pts_xl.extend([px,self._val_to_py(self.hx_l[i],self.GYC[0],max_x)])
            pts_xc.extend([px,self._val_to_py(self.hx_c[i],self.GYC[0],max_x)])
            pts_e .extend([px,self._val_to_py(self.he[i],  self.GYC[1],max_e)])
            pts_F .extend([px,self._val_to_py(self.hF[i],  self.GYC[2],max_F)])

        # Línea horizontal del setpoint (constante)
        py_xd = self._val_to_py(sv["xd"],self.GYC[0],max_x)
        c.coords(self.line_xd,self.GX0,py_xd,self.GX1,py_xd)

        # Actualizar polilíneas (mínimo 4 valores = 2 puntos)
        if len(pts_xl)>=4: c.coords(self.line_xl,*pts_xl)
        else:              c.coords(self.line_xl,0,0,0,0)
        if len(pts_xc)>=4: c.coords(self.line_xc,*pts_xc)
        else:              c.coords(self.line_xc,0,0,0,0)
        if len(pts_e)>=4:  c.coords(self.line_e ,*pts_e)
        else:              c.coords(self.line_e ,0,0,0,0)
        if len(pts_F)>=4:  c.coords(self.line_F ,*pts_F)
        else:              c.coords(self.line_F ,0,0,0,0)

        # Actualizar etiquetas X — muestran tiempo real
        # t_now en GX1, t_now-TWIN en GX0
        for k in range(0,11,2):
            secs_atras = self.TWIN - k*self.TWIN/10
            t_label = t_now - secs_atras
            if t_label < 0:
                c.itemconfig(f"xlab_{k}",text="")
            else:
                c.itemconfig(f"xlab_{k}",text=f"{t_label:.1f}")

    def _draw(self):
        c=self.cv; sc=self.sys_c; sv=self.sv
        for nm,(xt,yt,yb,vmin,vmax) in self.SDEFS.items():
            val=sv[nm]; fr=(val-vmin)/(vmax-vmin)
            yh=yb-fr*(yb-yt)
            c.coords(self.hdl[nm],xt-10,yh-10,xt+10,yh+10)
            c.itemconfig(self.slv[nm],text=f"{val:.2f}")
        cx=self.CX
        ym_c=self.EY-sc.x*self.PPM; ym_c=max(110,min(500,ym_c))
        rm=18+sv["m"]/8*8
        self._draw_spring(cx,self.AY+8,ym_c-rm)
        self._draw_damper(cx,ym_c-rm)
        c.coords(self.mass_body,cx-rm,ym_c-rm,cx+rm,ym_c+rm)
        hi=rm*0.30
        c.coords(self.mass_hi,cx-rm*0.45-hi/2,ym_c-rm*0.45-hi/2,
                              cx-rm*0.45+hi/2,ym_c-rm*0.45+hi/2)
        c.coords(self.mass_lbl,cx,ym_c)
        yxd=self.EY-sv["xd"]*self.PPM; yxd=max(110,min(500,yxd))
        c.coords(self.xd_line,cx-82,yxd,cx+82,yxd)
        c.coords(self.xd_lbl,cx+92,yxd)
        F=self.lastF
        if abs(F)>0.5:
            yfe=max(115,min(505,ym_c-F*3.2))
            c.coords(self.F_arr,cx,ym_c,cx,yfe)
            c.coords(self.F_lbl,cx+28,(ym_c+yfe)/2)
            c.itemconfig(self.F_arr,state="normal"); c.itemconfig(self.F_lbl,state="normal")
        else:
            c.itemconfig(self.F_arr,state="hidden"); c.itemconfig(self.F_lbl,state="hidden")
        self._update_metrics()
        self._draw_graphs()

    def _tick(self):
        if self.running:
            for step in range(self.SPT):
                self.sys_l.step(0.0)
                e=self.sys_c.xd-self.sys_c.x; de=-self.sys_c.v
                F=self.fis.infer(e,de)
                self.lastF=F; self.sys_c.step(F)
                # Guardar 1 de cada 5 puntos
                if step%5==4:
                    self.ht.append(self.sys_c.t)
                    self.hx_l.append(self.sys_l.x)
                    self.hx_c.append(self.sys_c.x)
                    self.hv.append(self.sys_c.v)
                    self.he.append(e); self.hF.append(F)
            self._draw()
        self.root.after(20,self._tick)

    def _reset(self):
        sv=self.sv
        for s in (self.sys_l,self.sys_c):
            s.m=sv["m"];s.k=sv["k"];s.b=sv["b"];s.xd=sv["xd"];s.reset()
        self.ht.clear();self.hx_l.clear();self.hx_c.clear()
        self.hv.clear();self.he.clear();self.hF.clear();self.lastF=0.0

    def _export(self):
        if self._exp:return
        if len(self.ht)<5:
            self.cv.itemconfig(self.id_exp,text="Inicia primero");return
        self._exp=True;self.cv.itemconfig(self.id_exp,text="Exportando...")
        d=(list(self.ht),list(self.hx_l),list(self.hx_c),
           list(self.hv),list(self.he),list(self.hF),
           self.sys_c.m,self.sys_c.k,self.sys_c.b,self.sys_c.xd,
           self.sys_c.wn(),self.sys_c.zeta())
        def w():
            p,err=exportar_excel(*d);self._exp=False
            if err:
                self.root.after(0,lambda:self.cv.itemconfig(self.id_exp,text=f"✗ {err}"))
            else:
                self.root.after(0,lambda:self.cv.itemconfig(
                    self.id_exp,text=f"✔ Excel guardado"))
                self.root.after(0,lambda:messagebox.showinfo(
                    "Excel generado",
                    "Se genero el archivo Excel con los datos y graficas\n"
                    "de la simulacion actual.\n\n"
                    f"Archivo: {os.path.basename(p)}\n"
                    "Ubicacion: Escritorio / MRA_Difuso"))
                try:os.startfile(p)
                except:pass
        threading.Thread(target=w,daemon=True).start()

    def _mostrar_ayuda(self):
        """Explica que significan las formulas y parametros del simulador."""
        msg=(
        "EXPLICACION DE LAS FORMULAS Y PARAMETROS\n"
        "==========================================\n\n"
        "1) ECUACION DE LA PLANTA (el sistema fisico):\n"
        "      m*x'' + b*x' + k*x = F(t)\n\n"
        "   Es la 2da Ley de Newton aplicada a la masa. Dice que la\n"
        "   fuerza F que aplica el controlador debe vencer:\n"
        "     - m*x''  -> la inercia de la masa (resistencia a acelerar)\n"
        "     - b*x'   -> el rozamiento del amortiguador (frena)\n"
        "     - k*x    -> la fuerza del resorte (jala hacia x=0)\n\n"
        "2) FRECUENCIA NATURAL:\n"
        "      wn = raiz(k/m)   [rad/s]\n"
        "   Que tan rapido oscila el sistema por su propia fisica.\n"
        "   Mas resorte (k) o menos masa (m) = oscila mas rapido.\n\n"
        "3) COEFICIENTE DE AMORTIGUAMIENTO:\n"
        "      z (zeta) = b / (2*raiz(k*m))\n"
        "   Mide cuanto se amortiguan las oscilaciones:\n"
        "     - z < 1  -> SUBAMORTIGUADO (oscila antes de parar)\n"
        "     - z = 1  -> CRITICO (llega sin oscilar, lo mas rapido)\n"
        "     - z > 1  -> SOBREAMORTIGUADO (llega lento, sin oscilar)\n\n"
        "4) ERROR DE POSICION:\n"
        "      e(t) = xd - x(t)\n"
        "   Cuanto le falta a la masa para llegar al objetivo (xd).\n"
        "   Es la entrada principal del controlador difuso.\n\n"
        "5) FUERZA DE CONTROL:\n"
        "      F = FIS(e, e')\n"
        "   El controlador difuso (FIS Mamdani) decide cuanta fuerza\n"
        "   aplicar segun el error (e) y su velocidad de cambio (e').\n\n"
        "6) CONDICIONES INICIALES:\n"
        "      x0 = xd ,  v0 = 0\n"
        "   La masa arranca en el setpoint con velocidad cero, igual\n"
        "   que el ejemplo de MATLAB/Simulink (deflexion inicial).\n\n"
        "7) PASO DE INTEGRACION:\n"
        "      dt = 0.001 s\n"
        "   Cada cuanto tiempo se recalcula la posicion (metodo de\n"
        "   Euler). Mas pequeno = simulacion mas precisa.\n\n"
        "POR QUE ESTAN AQUI:\n"
        "Estas formulas son el corazon del proyecto: definen el\n"
        "modelo matematico del sistema (rubrica: 'Manejo de modelos')\n"
        "y conectan la fisica real con el controlador difuso.")
        messagebox.showinfo("Ayuda - Formulas del simulador", msg)

    def _export_png(self):
        """Genera gráficas PNG de alta calidad con matplotlib para el informe."""
        if len(self.ht)<5:
            messagebox.showwarning("Sin datos todavia",
                "Primero presiona INICIO y deja correr la simulacion unos\n"
                "segundos. Luego presiona IMG PNG para generar las graficas\n"
                "con los valores actuales de m, k, b y xd.")
            return
        self.cv.itemconfig(self.id_exp,text="Generando PNG...")
        # Capturar datos en el hilo principal
        d=dict(t=list(self.ht),xl=list(self.hx_l),xc=list(self.hx_c),
               e=list(self.he),F=list(self.hF),
               m=self.sys_c.m,k=self.sys_c.k,b=self.sys_c.b,xd=self.sys_c.xd,
               wn=self.sys_c.wn(),z=self.sys_c.zeta())
        def worker():
            try:
                import matplotlib
                matplotlib.use("Agg")
                import matplotlib.pyplot as plt
            except ImportError:
                self.root.after(0,lambda:messagebox.showerror(
                    "Falta una libreria",
                    "Necesitas instalar matplotlib para generar las graficas.\n\n"
                    "Abre la terminal y ejecuta:\n\n"
                    "     pip install matplotlib numpy\n\n"
                    "Luego vuelve a presionar IMG PNG."))
                return
            plt.rcParams.update({"font.size":11,"axes.grid":True,
                                 "grid.alpha":0.3,"grid.linestyle":"--",
                                 "lines.linewidth":2})
            folder=os.path.join(os.path.expanduser("~"),"Desktop","Graficas_MRA")
            os.makedirs(folder,exist_ok=True)
            ts=datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            t=d["t"]
            # ── Gráfica 1: posición ──────────────────────────────────────
            fig,ax=plt.subplots(figsize=(9,5))
            ax.plot(t,d["xl"],color="#1565C0",label="x(t) libre (sin control)")
            ax.plot(t,d["xc"],color="#C62828",label="x(t) controlado (FIS Mamdani)")
            ax.axhline(d["xd"],color="#2E7D32",ls="--",lw=1.8,label=f"setpoint xd={d['xd']:.1f} m")
            ax.axhline(0,color="black",lw=0.8,alpha=0.5)
            ax.set_xlabel("Tiempo t [s]"); ax.set_ylabel("Posicion x(t) [m]")
            ax.set_title("Respuesta de posicion: libre vs controlado con FIS",fontweight="bold")
            ax.legend(loc="upper right"); ax.set_xlim(0,t[-1])
            fig.tight_layout()
            p1=os.path.join(folder,f"posicion_{ts}.png")
            fig.savefig(p1,dpi=300,bbox_inches="tight"); plt.close(fig)
            # ── Gráfica 2: error ─────────────────────────────────────────
            fig,ax=plt.subplots(figsize=(9,4))
            ax.plot(t,d["e"],color="#6A1B9A",label="e(t)=xd-x(t)")
            ax.fill_between(t,d["e"],0,color="#6A1B9A",alpha=0.12)
            ax.axhline(0,color="black",lw=0.8,alpha=0.5)
            ax.set_xlabel("Tiempo t [s]"); ax.set_ylabel("Error e(t) [m]")
            ax.set_title("Evolucion del error de posicion",fontweight="bold")
            ax.legend(loc="upper right"); ax.set_xlim(0,t[-1])
            fig.tight_layout()
            p2=os.path.join(folder,f"error_{ts}.png")
            fig.savefig(p2,dpi=300,bbox_inches="tight"); plt.close(fig)
            # ── Gráfica 3: fuerza ────────────────────────────────────────
            fig,ax=plt.subplots(figsize=(9,4))
            ax.plot(t,d["F"],color="#E65100",label="F(t) salida del FIS")
            ax.fill_between(t,d["F"],0,color="#E65100",alpha=0.12)
            ax.axhline(0,color="black",lw=0.8,alpha=0.5)
            ax.set_xlabel("Tiempo t [s]"); ax.set_ylabel("Fuerza F(t) [N]")
            ax.set_title("Accion de control del FIS Mamdani",fontweight="bold")
            ax.legend(loc="upper right"); ax.set_xlim(0,t[-1])
            fig.tight_layout()
            p3=os.path.join(folder,f"fuerza_{ts}.png")
            fig.savefig(p3,dpi=300,bbox_inches="tight"); plt.close(fig)
            # ── Gráfica 4: funciones de pertenencia ──────────────────────
            fig,axes=plt.subplots(1,3,figsize=(13,4))
            cols=["#E24B4A","#E68A30","#888780","#3D8BDD","#1D9E75"]
            import numpy as _np
            for ax2,(R,xl,ti) in zip(axes,[
                (4.0,"Error e [m]","Pertenencia - Error"),
                (8.0,"Derivada de [m/s]","Pertenencia - de"),
                (30.0,"Fuerza F [N]","Pertenencia - Fuerza")]):
                h=R/2; univ=[(-R,-R,-h),(-R,-h,0),(-h,0,h),(0,h,R),(h,R,R)]
                xs=_np.linspace(-R,R,400)
                for idx,(a,b,cc) in enumerate(univ):
                    ys=[self.fis._tri(x,a,b,cc) for x in xs]
                    ax2.plot(xs,ys,color=cols[idx],label=LABELS[idx])
                    ax2.fill_between(xs,ys,alpha=0.1,color=cols[idx])
                ax2.set_xlabel(xl); ax2.set_ylabel("mu"); ax2.set_title(ti,fontsize=10)
                ax2.set_ylim(0,1.08); ax2.legend(ncol=5,fontsize=7)
            fig.tight_layout()
            p4=os.path.join(folder,f"membresia_{ts}.png")
            fig.savefig(p4,dpi=300,bbox_inches="tight"); plt.close(fig)
            try: os.startfile(folder)
            except: pass
            # Popup de confirmacion con los parametros usados
            msg=("Se generaron 4 graficas PNG (300 dpi) con TUS parametros:\n\n"
                 f"     m  = {d['m']:.2f} kg      (masa)\n"
                 f"     k  = {d['k']:.2f} N/m     (resorte)\n"
                 f"     b  = {d['b']:.2f} Ns/m    (amortiguamiento)\n"
                 f"     xd = {d['xd']:.2f} m       (setpoint)\n\n"
                 f"     wn = {d['wn']:.3f} rad/s\n"
                 f"     z  = {d['z']:.4f}  ("+("subamortiguado" if d['z']<1 else "sobreamortiguado")+")\n\n"
                 "Archivos generados:\n"
                 "  1. posicion_*.png   (libre vs FIS vs setpoint)\n"
                 "  2. error_*.png      (error e(t))\n"
                 "  3. fuerza_*.png     (fuerza de control F(t))\n"
                 "  4. membresia_*.png  (funciones de pertenencia)\n\n"
                 "Guardadas en:\n"
                 f"{folder}\n\n"
                 "Primera Corrida.")
            self.root.after(0,lambda:messagebox.showinfo(
                "Graficas PNG generadas correctamente",msg))
            self.root.after(0,lambda:self.cv.itemconfig(self.id_exp,text=""))
        threading.Thread(target=worker,daemon=True).start()

    def _hit(self,mx,my):
        for nm,(xt,yt,yb,vmin,vmax) in self.SDEFS.items():
            fr=(self.sv[nm]-vmin)/(vmax-vmin); yh=yb-fr*(yb-yt)
            if abs(mx-xt)<=13 and abs(my-yh)<=13:return nm
        return None

    def _click(self,ev):
        x,y=ev.x,ev.y
        nm=self._hit(x,y)
        if nm:self.dragged=nm;return
        if 14<=x<=98  and 648<=y<=684:self.running=True;return
        if 104<=x<=184 and 648<=y<=684:self.running=False;return
        if 190<=x<=268 and 648<=y<=684:
            self.running=False;self._reset();self._draw();return
        if 274<=x<=350 and 648<=y<=684:self._export();return
        if 356<=x<=442 and 648<=y<=684:self._export_png();return
        if self.W-170<=x<=self.W-12 and 682<=y<=710:self._mostrar_ayuda();return

    def _drag(self,ev):
        if not self.dragged:return
        nm=self.dragged; xt,yt,yb,vmin,vmax=self.SDEFS[nm]
        yc=max(yt,min(yb,ev.y));fr=(yb-yc)/(yb-yt)
        self.sv[nm]=vmin+fr*(vmax-vmin)
        self._reset();self._draw()

    def _release(self,ev):self.dragged=None

    def _hover(self,ev):
        x,y=ev.x,ev.y
        over=bool(self._hit(x,y)) or (14<=x<=442 and 648<=y<=684) \
             or (self.W-170<=x<=self.W-12 and 682<=y<=710)
        self.cv.config(cursor="hand2" if over else "")

if __name__=="__main__":
    root=tk.Tk(); App(root); root.mainloop()