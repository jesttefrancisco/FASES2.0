"""Curva de avance ideal de la Carta Gantt SF211. No modifica programación ni registros.
Cada fase tiene el mismo peso; sus pisos se ponderan de forma uniforme, igual al
criterio de avance del Dashboard. Dentro de una tarea fase/piso, el avance ideal
se distribuye de forma lineal entre sus jornadas lunes-viernes, sin feriados.
"""
from bisect import bisect_right
from calendar import monthrange
from datetime import date, timedelta
from statistics import mean

PHASES=('fase1','fase2','fase3','fase4')
KEYS=('general',)+PHASES
PLAN_NOTE=('Avance ideal calculado desde las fechas oficiales de la Carta Gantt: cuatro fases con igual peso, '
           'pisos con igual peso dentro de cada fase y avance lineal por día lunes a viernes (sin descontar feriados). '
           'La línea ideal siempre llega al 100%, aunque se seleccione una meta parcial para las tendencias.')


def last_business_day(d):
    end=d.replace(day=monthrange(d.year,d.month)[1])
    while end.weekday()>4:end-=timedelta(days=1)
    return end


def make_plan(gantt, finish_overrides=None):
    schedule={}
    overrides=finish_overrides or {}
    used=set()
    for k in PHASES:
        tasks=gantt.get(k.upper(),[])
        if not tasks:raise ValueError(f'No hay fechas programadas para {k}.')
        if len({label for label,_ in tasks})!=len(tasks):raise ValueError(f'Hay pisos duplicados en {k}.')
        periods=[]
        for floor,start_txt in tasks:
            start=date.fromisoformat(str(start_txt)[:10]);end=last_business_day(start)
            key=(k.upper(),floor)
            if key in overrides:
                end=date.fromisoformat(str(overrides[key])[:10]);used.add(key)
                if end<start or (end.year,end.month)!=(start.year,start.month) or end.weekday()>4:
                    raise ValueError(f'Fecha de término oficial inválida para {k} {floor}.')
            workdays=tuple(start+timedelta(days=i) for i in range((end-start).days+1) if (start+timedelta(days=i)).weekday()<5)
            if not workdays:raise ValueError(f'Sin jornadas programadas para {k} {floor}.')
            periods.append({'floor':floor,'start':start,'finish':end,'days':workdays})
        schedule[k]=periods
    if set(overrides)-used:raise ValueError("Existen fechas oficiales para tareas no programadas.")
    return schedule


def planned_at(schedule, dt):
    phases={k:mean(100*bisect_right(t['days'],dt)/len(t['days']) for t in schedule[k]) for k in PHASES}
    return {'general':mean(phases.values()),**phases}


def milestones(schedule):
    starts=[t['start'] for tasks in schedule.values() for t in tasks]
    ends={k:max(t['finish'] for t in schedule[k]) for k in PHASES}
    return min(starts), {'general':max(ends.values()),**ends}


def _month_dates(start, finish):
    cur=start.replace(day=1)
    while cur<=finish:
        yield min(last_business_day(cur),finish)
        cur=(cur.replace(day=28)+timedelta(days=4)).replace(day=1)


def summary(schedule, cut, actual):
    start,ends=milestones(schedule); finish=ends['general']; ideal=planned_at(schedule,cut)
    comparison=[]
    for k in KEYS:
        real=actual.get(k); gap=None if real is None else real-ideal[k]
        remaining=(ends[k]-cut).days
        required=None if real is None else (0. if real>=100 else ((100-real)*7/remaining if remaining>0 else None))
        comparison.append({'key':k,'real':real,'ideal':ideal[k],'gap':gap,'end':ends[k],'required':required,
                           'status':'Sin dato' if real is None else ('Atrasado' if round(gap,1)<0 else ('Adelantado' if round(gap,1)>0 else 'En línea'))})
    months=[{'date':d,**planned_at(schedule,d)} for d in _month_dates(start,finish)]
    first_friday=start+timedelta(days=(4-start.weekday())%7)
    weekdates=[first_friday+timedelta(days=i) for i in range(0,max(0,(finish-first_friday).days)+1,7) if first_friday+timedelta(days=i)<=finish]
    if not weekdates or weekdates[-1]!=finish:weekdates.append(finish)
    weeks=[{'date':d,**planned_at(schedule,d)} for d in weekdates]
    # Curva diaria desde cero (el día previo al comienzo) hasta fin planificado.
    daily=[(start-timedelta(days=1),0.)]+[(start+timedelta(days=i),planned_at(schedule,start+timedelta(days=i))['general']) for i in range((finish-start).days+1)]
    return {'start':start,'finish':finish,'comparison':comparison,'monthly':months,'weekly':weeks,'daily':daily,'ideal':ideal}
