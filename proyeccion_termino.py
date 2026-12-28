"""Informe de tendencia de terminaciones SF211. No escribe en Supabase.
Los valores de weekly_history están en puntos porcentuales (0 a 100).
"""
from datetime import date, datetime, timedelta
from io import BytesIO
import math
from statistics import mean
from avance_programado import make_plan, summary as planned_summary, PLAN_NOTE

METRICS = {'general':'Avance General', 'fase1':'Fase 1', 'fase2':'Fase 2', 'fase3':'Fase 3', 'fase4':'Fase 4'}
NAVY = '#1E365F'
LIGHT = '#E8EEF8'
SCENARIOS = [
    ('historico', 'Tendencia histórica', '#E88739', 'dash', 'Regresión de todos los cortes'),
    ('reciente', 'Ritmo reciente', '#70A64B', 'dash', 'Regresión de los últimos N cortes'),
    ('base', 'Escenario base', '#BF1726', 'solid', 'Promedio de ambos ritmos'),
]
NOTES = [
    'Fecha de término = fecha de corte + (meta – avance actual) / ritmo diario de cada escenario.',
    'Tendencia histórica: regresión lineal sobre todas las fechas de avance válido.',
    'Ritmo reciente: regresión lineal sobre los últimos N cortes, en días calendario.',
    'Escenario base: promedio aritmético de los ritmos histórico y reciente, sin redondearlos antes de calcular.',
    'Supuesto: ritmo constante; no considera hitos, estacionalidad, recursos ni dependencias entre partidas.',
    'La proyección por fase es referencial y no sustituye la Carta Gantt ni la ruta crítica.',
    'El corte corresponde al último registro oficial, no a cambios en vivo aún sin registrar. Los días se redondean hacia arriba.',
    'Sin ritmo positivo o datos suficientes, no se inventa una fecha de término.',
]


def percent(v):
    if v is None or isinstance(v,bool): return None
    try:
        x=float(str(v).strip().rstrip('%').replace(',','.'))
        return x if math.isfinite(x) and 0 <= x <= 100 else None
    except (ValueError,TypeError): return None


def date_value(v):
    if isinstance(v,datetime): return v.date()
    if isinstance(v,date): return v
    if isinstance(v,str):
        for pattern in ('%Y-%m-%d','%d-%m-%Y','%d/%m/%Y'):
            try: return datetime.strptime(v[:10],pattern).date()
            except ValueError: pass
    return None


def clean_history(rows):
    by_date={}; rejected=0; duplicates=0; missing_phases=0
    for raw in rows or []:
        d=date_value(raw.get('update_date'))
        general=percent(raw.get('general'))
        if d is None or general is None:
            rejected+=1; continue
        item={'date':d,'general':general, **{k:percent(raw.get(k)) for k in METRICS if k!='general'}}
        if d in by_date: duplicates+=1
        by_date[d]=item
    hist=sorted(by_date.values(),key=lambda row:row['date'])
    missing_phases=sum(any(r[k] is None for k in METRICS if k!='general') for r in hist)
    return hist, {'rejected':rejected,'duplicates':duplicates,'missing_phases':missing_phases}


def daily_slope(rows,key):
    good=[(r['date'],r[key]) for r in rows if r[key] is not None]
    if len(good)<2: return None
    x=[(d-good[0][0]).days for d,y in good]; y=[y for d,y in good]
    xm,ym=mean(x),mean(y); div=sum((v-xm)**2 for v in x)
    if not div: return None
    return sum((a-xm)*(b-ym) for a,b in zip(x,y))/div


def predict(cut, current, goal, rate):
    out={'rate':rate,'weekly':None if rate is None else rate*7,'date':None,'days':None,'status':'Sin proyección'}
    if current is None: return out
    if current>=goal:
        out.update(date=cut,days=0,status='Meta alcanzada'); return out
    if rate is None or rate<=1e-12: return out
    raw=(goal-current)/rate
    # Un ritmo muy pequeño no permite una fecha interpretable; evita overflow.
    if not math.isfinite(raw) or raw>36525:
        out['status']='Horizonte > 100 años'; return out
    days=math.ceil(raw-1e-10)
    try: out.update(date=cut+timedelta(days=days),days=days,status='Proyección')
    except OverflowError: out['status']='Fecha fuera de rango'
    return out


def calculate_report(rows, goal=100., recent=6, gantt_plan=None, gantt_finish_overrides=None):
    if not 0 < goal <= 100: raise ValueError('Meta fuera de 0–100%.')
    if recent<2: raise ValueError('Se necesitan al menos 2 cortes recientes.')
    hist,quality=clean_history(rows)
    if not hist: return None
    last=hist[-1]; tail=hist[-recent:]; cut=last['date']; result={}
    for key in METRICS:
        a=daily_slope(hist,key); b=daily_slope(tail,key)
        base=(a+b)/2 if a is not None and b is not None else None
        result[key]={name:predict(cut,last[key],goal,rate) for name,rate in [('historico',a),('reciente',b),('base',base)]}
    return {'history':hist,'quality':quality,'first':hist[0]['date'],'cut':cut,'elapsed':(cut-hist[0]['date']).days,
            'last':last,'goal':goal,'recent':recent,'effective':len(tail),'metrics':result,
            'plan':planned_summary(make_plan(gantt_plan,gantt_finish_overrides),cut,last) if gantt_plan is not None else None}


def fmt_pct(v, digits=1): return '—' if v is None else f'{v:.{digits}f}%'.replace('.',',')
def fmt_date(v): return v.strftime('%d-%m-%Y') if v else '—'
def fmt_days(v): return str(v) if v is not None else '—'
def fmt_end(p): return fmt_date(p['date']) if p['date'] else p['status']


def scenario_rows(r):
    rows=[]
    for key,label,_,_,basis in SCENARIOS:
        p=r['metrics']['general'][key]
        rows.append([label,fmt_pct(p['weekly'],2),fmt_end(p),fmt_days(p['days']),
                     '—' if p['days'] is None else f"{p['days']/7:.1f}".replace('.',','),basis.replace('N',str(r['recent']))])
    return rows


def phase_rows(r):
    return [[METRICS[k],fmt_pct(r['last'][k]),fmt_pct(r['metrics'][k]['historico']['weekly'],2),
             fmt_pct(r['metrics'][k]['reciente']['weekly'],2),fmt_end(r['metrics'][k]['reciente']),
             fmt_end(r['metrics'][k]['historico']),fmt_days(r['metrics'][k]['reciente']['days'])] for k in METRICS if k!='general']


def parameter_rows(r):
    return [['Meta de avance',fmt_pct(r['goal'])],['N° de actualizaciones para ritmo reciente',str(r['recent'])],
            ['Primera actualización',fmt_date(r['first'])],['Fecha de corte (última actualización)',fmt_date(r['cut'])],
            ['Avance general actual',fmt_pct(r['last']['general'])],['Días transcurridos desde el inicio',str(r['elapsed'])],
            ['Actualizaciones registradas',str(len(r['history']))],['Actualizaciones efectivas (ritmo reciente)',str(r['effective'])]]


def series(r):
    data=[('Avance real', NAVY,'solid',[(x['date'],x['general']) for x in r['history']])]
    for k,label,color,dash,_ in SCENARIOS:
        p=r['metrics']['general'][k]
        if p['date'] and p['days'] and r['last']['general']<r['goal']:
            data.append((label,color,dash,[(r['cut'],r['last']['general']),(p['date'],r['goal'])]))
    if r.get('plan'):
        data.append(('Avance ideal programado','#7439A5','solid',r['plan']['daily']))
    return data


def fmt_gap(v):
    return '—' if v is None else (f'{v:+.1f} pp'.replace('.',',') if round(v,1) else '0,0 pp')


PLAN_HEAD=['Indicador','Avance real','Ideal al corte','Brecha real − ideal (pp)','Estado','Término programado','Ritmo requerido (pp/sem)']
TARGET_HEAD=['Fecha de control','Avance general','Fase 1','Fase 2','Fase 3','Fase 4']


def planned_rows(r):
    return [[METRICS[x['key']],fmt_pct(x['real']),fmt_pct(x['ideal']),fmt_gap(x['gap']),x['status'],fmt_date(x['end']),('—' if x['required'] is None else f"{x['required']:.2f}".replace('.',','))] for x in r['plan']['comparison']]


def target_rows(items):
    return [[fmt_date(x['date'])]+[fmt_pct(x[k]) for k in METRICS] for x in items]


SCENARIO_HEAD=['Escenario','Ritmo (% por semana)','Fecha de término','Días restantes','Semanas restantes','Base de cálculo']
PHASE_HEAD=['Fase','Avance actual','Ritmo histórico (%/sem)','Ritmo reciente (%/sem)','Término (reciente)','Término (histórico)','Días restantes (reciente)']
TITLE='Informe de proyección de fecha de término · Terminaciones Edificio San Francisco 211'


def build_pdf(r):
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, PageBreak
    from reportlab.graphics.shapes import Drawing, Line, String, Circle, PolyLine
    buf=BytesIO(); w,h=landscape(A4); width=w-56
    doc=SimpleDocTemplate(buf,pagesize=(w,h),leftMargin=28,rightMargin=28,topMargin=24,bottomMargin=24)
    style=getSampleStyleSheet(); navy=colors.HexColor(NAVY); light=colors.HexColor(LIGHT)
    title=ParagraphStyle('SFTitle',parent=style['Heading1'],fontSize=16,leading=19,textColor=navy,spaceAfter=5)
    heading=ParagraphStyle('SFHeading',parent=style['Heading2'],fontSize=11,leading=13,textColor=navy,spaceBefore=10,spaceAfter=5)
    body=ParagraphStyle('SFBody',parent=style['BodyText'],fontSize=8.5,leading=11,spaceAfter=3)
    small=ParagraphStyle('SFS',parent=body,fontSize=7.5,leading=9)
    th=ParagraphStyle('SFTH',parent=small,textColor=colors.white,fontName='Helvetica-Bold')
    def table(head, rows, widths, highlight=False):
        values=[[Paragraph(str(x),th) for x in head]]+[[Paragraph(str(x),small) for x in row] for row in rows]
        t=Table(values,colWidths=widths,repeatRows=1,hAlign='LEFT')
        cfg=[('BACKGROUND',(0,0),(-1,0),navy),('VALIGN',(0,0),(-1,-1),'MIDDLE'),('ROWBACKGROUNDS',(0,1),(-1,-1),[colors.white,light]),('LINEBELOW',(0,0),(-1,0),.7,navy),('BOTTOMPADDING',(0,0),(-1,-1),5),('TOPPADDING',(0,0),(-1,-1),5)]
        if highlight: cfg.append(('BACKGROUND',(0,-1),(-1,-1),colors.HexColor('#D4E2F6')))
        t.setStyle(TableStyle(cfg));return t
    base=r['metrics']['general']['base']
    story=[Paragraph(TITLE,title),Paragraph('Fuente: cortes registrados en weekly_history · Supabase. Modelo de regresión lineal.',body)]
    cells=[('AVANCE GENERAL ACTUAL',fmt_pct(r['last']['general'])),('FECHA DE CORTE',fmt_date(r['cut'])),('TÉRMINO PROYECTADO (BASE)',fmt_end(base)),('DÍAS RESTANTES (BASE)',fmt_days(base['days']))]
    cols=[]
    for i,(label,val) in enumerate(cells):
        color=colors.white if i==2 else navy
        a=ParagraphStyle(f'K{i}',parent=small,textColor=color,alignment=1,fontName='Helvetica-Bold',leading=10)
        b=ParagraphStyle(f'V{i}',parent=title,textColor=color,alignment=1,fontSize=18 if len(val)<15 else 11,leading=22)
        cols.append([Paragraph(label,a),Spacer(1,6),Paragraph(val,b)])
    kp=Table([cols],colWidths=[width/4]*4,rowHeights=[62]);kp.setStyle(TableStyle([('BACKGROUND',(0,0),(-1,-1),light),('BACKGROUND',(2,0),(2,0),navy),('VALIGN',(0,0),(-1,-1),'MIDDLE'),('BOX',(0,0),(-1,-1),1,colors.white),('INNERGRID',(0,0),(-1,-1),2,colors.white)]));story+=[kp,Paragraph('Supuestos y parámetros',heading)]
    pt=Table([[Paragraph(a,small),Paragraph(b,small)] for a,b in parameter_rows(r)],colWidths=[260,120],hAlign='LEFT');pt.setStyle(TableStyle([('ROWBACKGROUNDS',(0,0),(-1,-1),[colors.white,light]),('BOTTOMPADDING',(0,0),(-1,-1),2),('TOPPADDING',(0,0),(-1,-1),2)]));story+=[pt,Paragraph('Escenarios de proyección del término (avance general)',heading),table(SCENARIO_HEAD,scenario_rows(r),[165,100,115,72,75,width-527],True),Paragraph('Proyección por fase (referencial)',heading),table(PHASE_HEAD,phase_rows(r),[90,85,110,110,130,130,width-655]),PageBreak(),Paragraph('Avance real y proyección hasta la meta',title)]
    data=series(r); allpoints=[p for _,_,_,pts in data for p in pts]; xmin=min(d for d,v in allpoints); xmax=max(d for d,v in allpoints); span=max(1,(xmax-xmin).days)
    ch=300; d=Drawing(width,ch); lx,rx=48,width-22; ly,ry=56,ch-32
    def xp(t): return lx+(t-xmin).days/span*(rx-lx)
    def yp(v): return ly+v/100*(ry-ly)
    for n in range(0,101,20):
        yy=yp(n); d.add(Line(lx,yy,rx,yy,strokeColor=colors.HexColor('#DFE4EB'),strokeWidth=.5));d.add(String(lx-8,yy-3,f'{n}%',textAnchor='end',fontSize=8,fillColor=navy))
    for i in range(6):
        dt=xmin+timedelta(days=round(span*i/5));xx=xp(dt);d.add(Line(xx,ly,xx,ry,strokeColor=colors.HexColor('#DFE4EB'),strokeWidth=.5));d.add(String(xx,ly-14,dt.strftime('%m/%Y'),textAnchor='middle',fontSize=8,fillColor=navy))
    d.add(Line(lx,ly,rx,ly,strokeColor=navy,strokeWidth=.8));d.add(Line(lx,ly,lx,ry,strokeColor=navy,strokeWidth=.8));d.add(String(width/2,ch-12,f'Avance General: real, programado y proyección al {r["goal"]:g}%',fontName='Helvetica-Bold',fontSize=11,textAnchor='middle',fillColor=navy))
    for i,(name,col,dash,pts) in enumerate(data):
        cc=colors.HexColor(col); coords=[v for t,p in pts for v in (xp(t),yp(p))]
        if len(pts)>1: d.add(PolyLine(coords,strokeColor=cc,strokeWidth=2,strokeDashArray=[7,4] if dash=='dash' else None))
        if i==0:
            for t,p in pts: d.add(Circle(xp(t),yp(p),2.2,fillColor=cc,strokeColor=cc))
        x=lx+i*(rx-lx)/max(4,len(data));d.add(Line(x,18,x+22,18,strokeColor=cc,strokeWidth=2,strokeDashArray=[7,4] if dash=='dash' else None));d.add(String(x+27,15,name,fillColor=navy,fontSize=8))
    story+=[d,Paragraph('Metodología y consideraciones',heading)]
    story += [Paragraph('• '+n,body) for n in NOTES]
    q=r['quality'];story.append(Paragraph(f'Control de calidad: {q["rejected"]} cortes inválidos excluidos; {q["duplicates"]} duplicados consolidados; {q["missing_phases"]} cortes con alguna fase sin dato.',small))
    if r.get('plan'):
        plan=r['plan']; pc=plan['comparison'][0]
        story += [PageBreak(),Paragraph('Avance ideal según programación',title),
                  Paragraph(f'Fecha de corte: {fmt_date(r["cut"])} · Avance real: {fmt_pct(pc["real"])} · Ideal al corte: {fmt_pct(pc["ideal"])} · Brecha: {fmt_gap(pc["gap"])} · Término programado: {fmt_date(plan["finish"])}',body),
                  Paragraph('Real versus programado por fase',heading),table(PLAN_HEAD,planned_rows(r),[100,90,90,105,95,110,width-590]),
                  Paragraph('Metas acumuladas al cierre de cada mes o término oficial',heading),
                  table(TARGET_HEAD,target_rows([x for x in plan['monthly'] if x['date']>=r['cut']] or plan['monthly'][-1:]),[width/6]*6),
                  Spacer(1,6),Paragraph(PLAN_NOTE,small),Paragraph('Ritmo requerido: avance restante hasta 100% / semanas calendario disponibles al término programado de cada fase o del proyecto.',small)]
    def footer(canvas,doc):
        canvas.setFont('Helvetica',8);canvas.setFillColor(navy);canvas.drawString(28,12,'San Francisco 211 · FASES 2.0');canvas.drawRightString(w-28,12,f'Página {doc.page}')
    doc.build(story,onFirstPage=footer,onLaterPages=footer);return buf.getvalue()


def build_excel(r):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.chart import ScatterChart, Reference, Series
    from openpyxl.utils import get_column_letter
    from openpyxl.utils.datetime import to_excel
    wb=Workbook();ws=wb.active;ws.title='Informe';ws.sheet_view.showGridLines=False
    ws.merge_cells('A1:G1');ws['A1']=TITLE;ws['A1'].font=Font(bold=True,size=15,color=NAVY[1:]);ws.row_dimensions[1].height=25
    ws.append(['Fuente: weekly_history · Supabase']);ws.append([])
    base=r['metrics']['general']['base'];ws.append(['Avance general actual',r['last']['general']/100,'Fecha de corte',r['cut'],'Término base',base['date'] or base['status'],'Días restantes',base['days']]);ws['B4'].number_format='0.0%';ws['D4'].number_format='DD-MM-YYYY';ws['F4'].number_format='DD-MM-YYYY'
    ws.append([]);ws.append(['Supuestos y parámetros','Valor']);heads=[6]
    for a,b in parameter_rows(r):ws.append([a,b])
    ws.append([]);ws.append(SCENARIO_HEAD);heads.append(ws.max_row)
    for key,label,_,_,basis in SCENARIOS:
        p=r['metrics']['general'][key];ws.append([label,None if p['weekly'] is None else p['weekly']/100,p['date'] or p['status'],p['days'],None if p['days'] is None else p['days']/7,basis.replace('N',str(r['recent']))]);j=ws.max_row;ws.cell(j,2).number_format='0.00%';ws.cell(j,3).number_format='DD-MM-YYYY';ws.cell(j,5).number_format='0.0'
    ws.append([]);ws.append(PHASE_HEAD);heads.append(ws.max_row)
    for k in METRICS:
        if k=='general':continue
        hist,rec=r['metrics'][k]['historico'],r['metrics'][k]['reciente'];v=r['last'][k];ws.append([METRICS[k],None if v is None else v/100,None if hist['weekly'] is None else hist['weekly']/100,None if rec['weekly'] is None else rec['weekly']/100,rec['date'] or rec['status'],hist['date'] or hist['status'],rec['days']]);j=ws.max_row
        for c in [2,3,4]:ws.cell(j,c).number_format='0.00%'
        for c in [5,6]:ws.cell(j,c).number_format='DD-MM-YYYY'
    for j in heads:
        ws.row_dimensions[j].height=34
        for c in ws[j]:c.fill=PatternFill('solid',fgColor=NAVY[1:]);c.font=Font(color='FFFFFF',bold=True);c.alignment=Alignment(wrap_text=True,vertical='center')
    for i,w in enumerate([42,23,25,23,23,48,25,18],1):ws.column_dimensions[get_column_letter(i)].width=w
    ws.freeze_panes='B7'; data=wb.create_sheet('Datos');data.append(['Fecha']+list(METRICS.values()));data.freeze_panes='B2'
    for row in r['history']:
        data.append([row['date']]+[None if row[k] is None else row[k]/100 for k in METRICS]);j=data.max_row;data.cell(j,1).number_format='DD-MM-YYYY'
        for c in range(2,7):data.cell(j,c).number_format='0.0%'
    for i in range(1,7):data.column_dimensions[get_column_letter(i)].width=20
    graph=wb.create_sheet('Gráfico');chart=ScatterChart();chart.title=f'Avance real y proyección al {r["goal"]:g}%';chart.x_axis.title='Fecha';chart.x_axis.numFmt='mmm yyyy';chart.y_axis.title='Avance acumulado';chart.y_axis.numFmt='0%';chart.y_axis.scaling.min=0;chart.y_axis.scaling.max=1;chart.width=29;chart.height=15
    for i,(label,color,dash,pts) in enumerate(series(r)):
        c=1+i*2;graph.cell(1,c,'Fecha');graph.cell(1,c+1,label)
        for j,(d,v) in enumerate(pts,2):graph.cell(j,c,to_excel(d)).number_format='DD-MM-YYYY';graph.cell(j,c+1,v/100).number_format='0.0%'
        s=Series(Reference(graph,min_col=c+1,min_row=2,max_row=len(pts)+1),Reference(graph,min_col=c,min_row=2,max_row=len(pts)+1),title=label);s.graphicalProperties.line.solidFill=color[1:];s.graphicalProperties.line.width=25000
        if dash=='dash':s.graphicalProperties.line.prstDash='dash'
        if i==0:s.marker.symbol='circle';s.marker.size=4
        chart.series.append(s)
    graph.add_chart(chart,'L2');notes=wb.create_sheet('Metodología');notes.column_dimensions['A'].width=120
    for n in NOTES:notes.append([n]);notes.cell(notes.max_row,1).alignment=Alignment(wrap_text=True);notes.row_dimensions[notes.max_row].height=32
    q=r['quality'];notes.append([f'Control de calidad: {q["rejected"]} cortes inválidos excluidos; {q["duplicates"]} duplicados consolidados; {q["missing_phases"]} cortes con alguna fase sin dato.'])
    if r.get('plan'):
        plan=r['plan']; pp=wb.create_sheet('Real vs programado');pp.append(PLAN_HEAD)
        for x in plan['comparison']:
            pp.append([METRICS[x['key']],None if x['real'] is None else x['real']/100,x['ideal']/100,x['gap'],x['status'],x['end'],x['required']]);j=pp.max_row
            for c in [2,3]:pp.cell(j,c).number_format='0.0%'
            pp.cell(j,4).number_format='+0.0;-0.0;0.0';pp.cell(j,6).number_format='DD-MM-YYYY';pp.cell(j,7).number_format='0.00'
            if x['gap'] is not None:pp.cell(j,4).font=Font(color='B91C1C' if x['gap']<0 else '15803D',bold=True)
        for title,key in [('Metas mensuales','monthly'),('Metas semanales','weekly')]:
            sheet=wb.create_sheet(title);sheet.append(TARGET_HEAD)
            for x in plan[key]:
                sheet.append([x['date']]+[x[k]/100 for k in METRICS]);j=sheet.max_row;sheet.cell(j,1).number_format='DD-MM-YYYY'
                for c in range(2,7):sheet.cell(j,c).number_format='0.0%'
        for sheet in [pp,wb['Metas mensuales'],wb['Metas semanales']]:
            sheet.freeze_panes='B2';sheet.row_dimensions[1].height=34
            for cell in sheet[1]:cell.fill=PatternFill('solid',fgColor=NAVY[1:]);cell.font=Font(color='FFFFFF',bold=True);cell.alignment=Alignment(wrap_text=True,vertical='center')
            for c in range(1,sheet.max_column+1):sheet.column_dimensions[get_column_letter(c)].width=24
        notes.append([PLAN_NOTE]);notes.row_dimensions[notes.max_row].height=42;notes.cell(notes.max_row,1).alignment=Alignment(wrap_text=True)
    buf=BytesIO();wb.save(buf);return buf.getvalue()


def render_projection_report(rows, live_general=None, gantt_plan=None, gantt_finish_overrides=None):
    import streamlit as st
    import pandas as pd
    import plotly.graph_objects as go
    st.markdown('## '+TITLE)
    st.caption('Fuente: historial oficial de actualizaciones · Supabase · Se recalcula al abrir el informe.')
    hist,quality=clean_history(rows)
    if not hist:
        st.warning('No hay cortes oficiales válidos. Registra el avance desde Comparación semanal para generar la proyección.');return
    a,b=st.columns(2)
    with a:goal=st.number_input('Meta de avance (%)',min_value=1.,max_value=100.,value=100.,step=1.,key='projection_goal')
    with b:recent=st.number_input('N° de actualizaciones para ritmo reciente',min_value=2,max_value=max(100,len(hist)),value=6,step=1,key='projection_recent')
    r=calculate_report(rows,float(goal),int(recent),gantt_plan=gantt_plan,gantt_finish_overrides=gantt_finish_overrides);base=r['metrics']['general']['base']
    st.markdown('''<style>.sfproj-kpi{background:#e8eef8;color:#1e365f;border-radius:8px;text-align:center;padding:16px 10px;min-height:120px;display:flex;flex-direction:column;justify-content:center;line-height:1.35}.sfproj-kpi b{font-size:25px;display:block;margin:8px 0}.sfproj-kpi span{font-size:12px;font-weight:700}.sfproj-kpi small{font-size:11px}.sfproj-kpi-main{background:#1e365f;color:#fff}.sfproj-scroll{overflow-x:auto}.sfproj-table{border-collapse:collapse;width:100%;font-size:13px;background:white;color:#1e365f}.sfproj-table td,.sfproj-table th{padding:8px;border-bottom:1px solid #d9e0ea;text-align:left}.sfproj-table th{background:#1e365f;color:white;position:relative}.sfproj-table tbody tr:nth-child(even){background:#eff3f9}.sfproj-table .sfproj-base{background:#d4e2f6!important;font-weight:700}</style>''',unsafe_allow_html=True)
    cards=[('AVANCE GENERAL ACTUAL',fmt_pct(r['last']['general']),'Último registro oficial'),('FECHA DE CORTE',fmt_date(r['cut']),'Última actualización registrada'),('TÉRMINO PROYECTADO (BASE)',fmt_end(base),'Promedio de ambos ritmos'),('DÍAS RESTANTES (BASE)',fmt_days(base['days']),'Desde la fecha de corte')]
    for i,(col,(label,value,sub)) in enumerate(zip(st.columns(4),cards)):
        col.markdown(f'<div class="sfproj-kpi {"sfproj-kpi-main" if i==2 else ""}"><span>{label}</span><b>{value}</b><small>{sub}</small></div>',unsafe_allow_html=True)
    if live_general is not None and abs(float(live_general)-r['last']['general'])>0.05:
        st.info(f'Avance del panel en vivo: {fmt_pct(float(live_general))}. El informe utiliza únicamente cortes oficiales registrados; registra el siguiente avance para incorporar los cambios.')
    if r['effective']<recent:st.warning(f'Solo hay {r["effective"]} cortes disponibles para el ritmo reciente.')
    if any(quality.values()):st.warning(f'Calidad del historial: {quality["rejected"]} inválidos excluidos, {quality["duplicates"]} duplicados consolidados, {quality["missing_phases"]} cortes con una o más fases sin dato.')
    st.markdown('### Supuestos y parámetros');st.dataframe(pd.DataFrame(parameter_rows(r),columns=['Parámetro','Valor']),hide_index=True,use_container_width=True)
    def html_table(head,rows,highlight=False,phase=False):
        from html import escape
        trs=[]
        for i,row in enumerate(rows):
            tds=[]
            for j,v in enumerate(row):
                if phase and j==1 and v!='—':
                    pct=float(v.replace('%','').replace(',','.'));tds.append(f'<td style="background:linear-gradient(90deg,#d9e6f9 {pct}%,transparent {pct}%);min-width:100px">{escape(v)}</td>')
                else:tds.append('<td>'+escape(str(v))+'</td>')
            cls=' class="sfproj-base"' if highlight and i==len(rows)-1 else ''
            trs.append('<tr'+cls+'>'+''.join(tds)+'</tr>')
        return '<div class="sfproj-scroll"><table class="sfproj-table"><thead><tr>'+''.join('<th>'+escape(v)+'</th>' for v in head)+'</tr></thead><tbody>'+''.join(trs)+'</tbody></table></div>'
    st.markdown('### Escenarios de proyección del término (avance general)');st.markdown(html_table(SCENARIO_HEAD,scenario_rows(r),True),unsafe_allow_html=True)
    st.markdown('### Proyección por fase (referencial)');st.markdown(html_table(PHASE_HEAD,phase_rows(r),phase=True),unsafe_allow_html=True)
    pending=[(METRICS[k],r['metrics'][k]['reciente']) for k in METRICS if k!='general' and (r['last'][k] is None or r['last'][k]<goal)]
    missing=[label for label,p in pending if p['date'] is None]
    if missing:st.warning('Sin proyección suficiente para: '+', '.join(missing)+'. No es posible afirmar una fecha para completar todas las fases.')
    elif pending:
        slow,p=max(pending,key=lambda kv:kv[1]['date']);st.caption(f'Fase con término referencial más tardío según ritmo reciente: {slow} · {fmt_date(p["date"])}. No equivale a la ruta crítica contractual.')
    if r.get('plan'):
        plan=r['plan']; pc=plan['comparison'][0]
        st.markdown('### Avance ideal según Carta Gantt')
        c1,c2,c3,c4=st.columns(4)
        c1.metric('Avance ideal al corte',fmt_pct(pc['ideal']))
        c2.metric('Real − programado',fmt_gap(pc['gap']))
        c3.metric('Término programado',fmt_date(plan['finish']))
        c4.metric('Ritmo requerido al 100%', '—' if pc['required'] is None else f"{pc['required']:.2f} pp/sem".replace('.',','))
        st.caption(f'Comparación en la misma fecha de corte ({fmt_date(r["cut"])}), no con la fecha de hoy. '+PLAN_NOTE)
        compare=pd.DataFrame(planned_rows(r),columns=PLAN_HEAD)
        def gap_color(v):
            return 'color: #b91c1c; font-weight: bold' if str(v).startswith('-') else ('color: #15803d; font-weight: bold' if str(v).startswith('+') else '')
        st.dataframe(compare.style.map(gap_color,subset=[PLAN_HEAD[3]]),hide_index=True,use_container_width=True)
        st.markdown('**Metas acumuladas mensuales**')
        st.markdown(html_table(TARGET_HEAD,target_rows([x for x in plan['monthly'] if x['date']>=r['cut']] or plan['monthly'][-1:])),unsafe_allow_html=True)
        with st.expander('Metas semanales programadas'):
            st.dataframe(pd.DataFrame(target_rows([x for x in plan['weekly'] if x['date']>=r['cut']] or plan['weekly'][-1:]),columns=TARGET_HEAD),hide_index=True,use_container_width=True)
        if goal==100 and base['date']:
            gap=(base['date']-plan['finish']).days
            if gap>0:st.warning(f'El escenario base proyecta terminar {gap} días calendario después del término programado, aun cuando alguna fase esté adelantada hoy.')
            elif gap<0:st.success(f'El escenario base proyecta terminar {-gap} días antes del término programado.')
    st.markdown('### Avance real y proyección hasta la meta')
    fig=go.Figure()
    for i,(name,color,dash,pts) in enumerate(series(r)):
        fig.add_trace(go.Scatter(x=[x for x,y in pts],y=[y for x,y in pts],name=name,mode='lines+markers' if i==0 else 'lines',line=dict(color=color,width=3,dash=dash),marker=dict(size=6),hovertemplate='%{x|%d-%m-%Y}<br>%{y:.1f}%<extra>'+name+'</extra>'))
    fig.update_layout(template='plotly_white',title=f'Avance General: real, programado y proyección al {goal:g}%',height=430,xaxis_title='Fecha',yaxis_title='Avance acumulado (%)',legend=dict(orientation='h',y=-.24),margin=dict(l=20,r=20,t=65,b=10));fig.update_yaxes(range=[0,105],ticksuffix='%');fig.update_xaxes(tickformat='%b %Y');st.plotly_chart(fig,use_container_width=True,config={'displayModeBar':False})
    st.markdown('### Metodología y consideraciones');st.markdown('\n'.join('- '+n for n in NOTES))
    if len(hist)<2:st.warning('Registra al menos dos fechas distintas para calcular una tendencia.')
    st.markdown('### Descargar informe')
    ca,cb=st.columns(2)
    with ca:
        try:st.download_button('Descargar PDF',build_pdf(r),file_name=f'SF211_Proyeccion_{r["cut"].isoformat()}.pdf',mime='application/pdf',use_container_width=True)
        except Exception:st.warning('No se pudo generar el PDF. El informe en pantalla sigue disponible.')
    with cb:
        try:st.download_button('Descargar Excel',build_excel(r),file_name=f'SF211_Proyeccion_{r["cut"].isoformat()}.xlsx',mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',use_container_width=True)
        except Exception:st.warning('No se pudo generar el Excel. El informe en pantalla sigue disponible.')
