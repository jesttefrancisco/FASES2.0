"""Pruebas independientes, sin conexión ni escritura a Supabase."""
from datetime import date, timedelta
from proyeccion_termino import calculate_report, clean_history, build_pdf, build_excel, series
from io import BytesIO
from openpyxl import load_workbook


def sample():
    start=date(2026,8,13)
    return [dict(update_date=(start+timedelta(days=i*7)).isoformat(),general=5+i*1.5,fase1=12+i*2.3,fase2=6+i*1.6,fase3=1+i*1.3,fase4=0+i*.5) for i in range(19)]


def run():
    rows=sample(); r=calculate_report(rows)
    assert r['last']['general']==32
    assert len(r['history'])==19 and r['effective']==6 and r['elapsed']==126
    for k in ('historico','reciente','base'):
        p=r['metrics']['general'][k]
        assert abs(p['weekly']-1.5)<1e-9
        assert p['days']==318 and p['date']==r['cut']+timedelta(days=318)
    assert len(series(r))==4
    assert calculate_report([],100,6) is None
    assert calculate_report(rows[:1])['metrics']['general']['base']['date'] is None
    r2=calculate_report(rows,30,6);assert r2['metrics']['general']['base']['days']==0
    flat=[dict(x,general=10,fase4=0) for x in rows];r3=calculate_report(flat);assert r3['metrics']['general']['base']['date'] is None
    negative=[dict(x,general=90-i) for i,x in enumerate(rows)];assert calculate_report(negative)['metrics']['general']['base']['date'] is None
    r4=calculate_report(rows+[dict(rows[-1]),dict(update_date='no',general=99)]);assert r4['quality']['duplicates']==1 and r4['quality']['rejected']==1
    r5=calculate_report([dict(x,fase4=None) for x in rows]);assert r5['metrics']['fase4']['reciente']['date'] is None
    assert calculate_report(rows[:3])['effective']==3
    pdf=build_pdf(r);assert pdf[:4]==b'%PDF';xlsx=build_excel(r);wb=load_workbook(BytesIO(xlsx));assert wb['Datos'].max_row==20 and wb['Informe']['B4'].value==.32 and len(wb['Gráfico']._charts)==1
    return pdf,xlsx

if __name__=='__main__':
    run();print('Pruebas correctas: tendencias, fechas, meta alcanzada, datos faltantes, duplicados y exportaciones.')
