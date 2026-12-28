"""Verifica el plan real del código, sin ejecutar Streamlit o acceder a Supabase."""
import ast
from datetime import date
from pathlib import Path
from io import BytesIO
from openpyxl import load_workbook
from avance_programado import make_plan, planned_at, summary
from proyeccion_termino import calculate_report, build_pdf, build_excel, series


def load_gantt():
    tree=ast.parse(Path(__file__).with_name('app.py').read_text())
    node=next(n for n in tree.body if isinstance(n,ast.Assign) and any(isinstance(t,ast.Name) and t.id=='GANTT_PLAN' for t in n.targets))
    # Esta expresión contiene exclusivamente listas de fechas declaradas en app.py.
    return eval(compile(ast.Expression(node.value),'GANTT_PLAN','eval'),{'__builtins__':{'enumerate':enumerate}})


def load_overrides():
    tree=ast.parse(Path(__file__).with_name('app.py').read_text())
    node=next(n for n in tree.body if isinstance(n,ast.Assign) and any(isinstance(t,ast.Name) and t.id=='GANTT_FINISH_OVERRIDES' for t in n.targets))
    return ast.literal_eval(node.value)


def verify_gantt(gantt,overrides,schedule):
    import pandas as pd
    tree=ast.parse(Path(__file__).with_name('app.py').read_text())
    node=next(n for n in tree.body if isinstance(n,ast.FunctionDef) and n.name=='build_gantt_df')
    env={'pd':pd,'GANTT_PLAN':gantt,'GANTT_FINISH_OVERRIDES':overrides,'phase_by_floor':lambda path,ph:pd.DataFrame()}
    exec(compile(ast.Module(body=[node],type_ignores=[]),'build_gantt_df','exec'),env)
    frame=env['build_gantt_df'](None,list(gantt),review_date='2027-08-31')
    assert len(frame)==36
    for k,tasks in schedule.items():
        for task in tasks:
            rr=frame[(frame['Fase']==k.upper().replace('FASE','Fase ')) & (frame['Piso']==task['floor'])].iloc[0]
            assert rr['Término'].date()==task['finish'] and rr['Inicio'].date()==task['start'] and rr['Días']==len(task['days'])
    last=frame.iloc[-1];assert last['Término'].date()==date(2027,8,30) and last['Días atraso']==1


def run():
    gantt=load_gantt();overrides=load_overrides();p=make_plan(gantt,overrides)
    assert len(overrides)==1 and overrides[('FASE4','Piso 9')]=='2027-08-30'
    old=make_plan(gantt)
    for ph,tasks in p.items():
        for i,t in enumerate(tasks):
            if ph=='fase4' and t['floor']=='Piso 9':assert t['finish']==date(2027,8,30)
            else:assert t==old[ph][i]
    verify_gantt(gantt,overrides,p)
    zero=planned_at(p,date(2026,6,30)); assert zero['general']==0
    end=planned_at(p,date(2027,8,30));assert end['general']==100
    cut=date(2026,12,22);actual=dict(general=31.7,fase1=54.7,fase2=35.3,fase3=27.3,fase4=9.4)
    planned=summary(p,cut,actual)
    assert round(planned['ideal']['general'],1)==29.6
    assert [round(planned['ideal'][k],1) for k in ['fase1','fase2','fase3','fase4']]==[63.3,29.4,18.3,7.2]
    assert round(planned['comparison'][0]['gap'],1)==2.1
    assert round(planned['comparison'][1]['gap'],1)==-8.6
    assert round(planned['comparison'][0]['required'],2)==1.90
    assert planned['finish']==date(2027,8,30)
    assert planned['monthly'][-1]['date']==date(2027,8,30) and planned['monthly'][-1]['general']==100
    assert planned_at(p,date(2027,8,29))['general']<100
    assert planned['daily'][-1]==(date(2027,8,30),100.0)
    assert planned['weekly'][-1]['date']==planned['finish'] and planned['weekly'][-1]['general']==100
    assert all(b>=a for (_,a),(_,b) in zip(planned['daily'],planned['daily'][1:]))
    assert abs(planned_at(p,date(2026,12,31))['general']-100/3)<1e-10
    assert planned_at(p,date(2026,12,25))==planned_at(p,date(2026,12,26))
    assert summary(p,cut,{**actual,'fase1':None})['comparison'][1]['gap'] is None
    # Se usan puntos sintéticos anteriores para probar exportación, no se reconstruye historial real.
    rows=[dict(update_date='2026-08-13',general=5,fase1=8,fase2=5,fase3=3,fase4=4),dict(update_date='2026-11-25',general=24,fase1=44,fase2=25,fase3=20,fase4=7),dict(update_date=cut.isoformat(),**actual)]
    r=calculate_report(rows,100,6,gantt_plan=gantt,gantt_finish_overrides=overrides)
    assert len(series(r))==5 and series(r)[-1][0]=='Avance ideal programado'
    x=build_excel(r);wb=load_workbook(BytesIO(x));assert 'Metas semanales' in wb.sheetnames and 'Metas mensuales' in wb.sheetnames and 'Real vs programado' in wb.sheetnames
    assert round(wb['Real vs programado']['C2'].value*100,1)==29.6
    assert len(wb['Gráfico']._charts[0].series)==5
    pdf=build_pdf(r);assert pdf.startswith(b'%PDF')
    # No se afecta la línea ideal cuando la meta elegida es inferior a 100%.
    assert calculate_report(rows,80,6,gantt_plan=gantt,gantt_finish_overrides=overrides)['plan']['daily'][-1][1]==100
    return pdf,x

if __name__=='__main__':
    run();print('Prueba del plan: 36 tareas, avance ideal, brechas, fin programado, curva y exportaciones correctos.')
