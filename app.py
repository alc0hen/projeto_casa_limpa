import os
import json
import random
from datetime import datetime, timedelta
from flask import Flask, render_template, request, redirect, url_for, flash, jsonify, session
import gspread
from gspread.exceptions import WorksheetNotFound
from google.oauth2.service_account import Credentials
from dotenv import load_dotenv

# Load environment variables
load_dotenv()

app = Flask(__name__)
app.secret_key = os.getenv("FLASK_SECRET_KEY", "casa-limpa-secret-key-2026")

# Database setup mapping
SHEET_ID = os.getenv("GOOGLE_SHEET_ID")
CREDS_JSON = os.getenv("GOOGLE_SERVICE_ACCOUNT_JSON")

INITIAL_RESIDENTS = [
    ["id", "nome", "turnos_presentes"],
    ["M01", "Alex", ""], ["M02", "Grazy", ""],
    ["M03", "Alice", ""], ["M04", "Tokyo", ""],
    ["M05", "Melqui", ""]
]

INITIAL_TASKS = [
    ["id", "nome_tarefa", "periodicidade", "turno_momento", "peso", "depende_de", "restricao_pessoa"],
    ["T01", "Lavar a louça (Manhã)", "daily", "manha", 3, "", ""],
    ["T02", "Limpar a pia (Manhã)", "daily", "manha", 1, "T01", "same_person"],
    ["T03", "Guardar a louça (Manhã)", "daily", "manha", 2, "T01", "different_person"],
    ["T04", "Lavar a louça (Tarde)", "daily", "tarde", 3, "", ""],
    ["T05", "Limpar a pia (Tarde)", "daily", "tarde", 1, "T04", "same_person"],
    ["T06", "Guardar a louça (Tarde)", "daily", "tarde", 2, "T04", "different_person"],
    ["T07", "Lavar a louça (Noite)", "daily", "noite", 3, "", ""],
    ["T08", "Limpar a pia (Noite)", "daily", "noite", 1, "T07", "same_person"],
    ["T09", "Guardar a louça (Noite)", "daily", "noite", 2, "T07", "different_person"],
    ["T10", "Limpar o fogão (Meio da Semana)", "midweek", "livre", 4, "", ""],
    ["T11", "Limpar o fogão (Fim de Semana)", "weekend", "livre", 4, "", ""],
    ["T12", "Retirar o lixo", "thrice_weekly", "livre", 2, "", ""],
    ["T14", "Lavar a lixeira", "weekly_when_dirty", "livre", 3, "", ""],
    ["T15", "Varrer a casa", "twice_weekly", "livre", 3, "", ""],
    ["T16", "Lavar a pá de lixo", "after_sweeping", "livre", 1, "T15", "same_person"],
    ["T17", "Passar pano / Lavar o chão", "after_sweeping", "livre", 4, "T15", "different_person"],
    ["T18", "Lavar panos de chão e de prato", "every_3_days", "livre", 3, "", ""],
    ["T19", "Lavar o banheiro", "weekly", "livre", 5, "", ""],
    ["T20", "Limpar eletrodomésticos (Air Fryer, etc)", "weekly", "livre", 3, "", ""],
    ["T21", "Limpar armários e prateleiras da cozinha", "weekly", "livre", 4, "", ""],
    ["T22", "Limpar a geladeira", "weekly", "livre", 5, "", ""],
    ["T23", "Limpar portas e janelas", "weekly", "livre", 4, "", ""],
    ["T24", "Vasculhar paredes e teto", "biweekly", "livre", 3, "", ""],
    ["T25", "Limpar varandas", "twice_weekly", "livre", 3, "", ""]
]

RESIDENT_PROFILES = {
    'M01': {'color': '#E11D48', 'color_soft': '#FFF1F2', 'color_border': '#FECDD3'},  # Rose
    'M02': {'color': '#7C3AED', 'color_soft': '#F5F3FF', 'color_border': '#DDD6FE'},  # Violet
    'M03': {'color': '#0284C7', 'color_soft': '#F0F9FF', 'color_border': '#BAE6FD'},  # Sky
    'M04': {'color': '#059669', 'color_soft': '#ECFDF5', 'color_border': '#A7F3D0'},  # Emerald
    'M05': {'color': '#D97706', 'color_soft': '#FFFBEB', 'color_border': '#FDE68A'},  # Amber
}

PERIODICITY_LABELS = {
    'daily': ('Diária', 1),
    'every_2_days': ('A cada 2 dias', 2),
    'every_3_days': ('A cada 3 dias', 3),
    'thrice_weekly': ('3x por semana', 2),
    'twice_weekly': ('2x por semana', 3),
    'weekly': ('Semanal', 7),
    'weekly_when_dirty': ('Semanal', 7),
    'biweekly': ('Quinzenal', 14),
    'midweek': ('Meio da semana', 4),
    'weekend': ('Fim de semana', 4),
    'after_sweeping': ('Após varrer', 3),
}

DIAS_SEMANA = ['Segunda-feira', 'Terça-feira', 'Quarta-feira', 'Quinta-feira', 'Sexta-feira', 'Sábado', 'Domingo']
DIAS_SEMANA_ABREV = ['Seg', 'Ter', 'Qua', 'Qui', 'Sex', 'Sáb', 'Dom']
MESES = ['', 'janeiro', 'fevereiro', 'março', 'abril', 'maio', 'junho', 'julho', 'agosto', 'setembro', 'outubro', 'novembro', 'dezembro']


def enrich_resident(m):
    m_id = str(m.get('id', ''))
    profile = RESIDENT_PROFILES.get(m_id, {
        'color': '#2563EB',
        'color_soft': '#EFF6FF',
        'color_border': '#BFDBFE'
    })
    nome = str(m.get('nome', 'Morador')).strip()
    return {
        'id': m_id,
        'nome': nome,
        'initial': nome[0].upper() if nome else 'M',
        'color': profile['color'],
        'color_soft': profile['color_soft'],
        'color_border': profile['color_border']
    }


def format_date_long(d):
    return f"{DIAS_SEMANA[d.weekday()]}, {d.day} de {MESES[d.month]}"


def parse_date_safe(date_str):
    if not date_str:
        return None
    s = str(date_str).strip()
    for fmt in ('%Y-%m-%d', '%d/%m/%Y'):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    return None


def get_google_sheets_client():
    scopes = ["https://www.googleapis.com/auth/spreadsheets", "https://www.googleapis.com/auth/drive"]
    try:
        creds_dict = json.loads(CREDS_JSON)
        creds = Credentials.from_service_account_info(creds_dict, scopes=scopes)
        return gspread.authorize(creds)
    except Exception as e:
        print(f"Error authenticating: {e}")
        return None


def setup_database_if_needed(sheet):
    """Fallback only: creates sheets if they are literally missing."""
    for title, data in [("tab_moradores", INITIAL_RESIDENTS),
                        ("tab_tarefas", INITIAL_TASKS),
                        ("tab_historico", [["data", "id_tarefa", "id_morador", "concluido"]]),
                        ("tab_presencas", [["data", "id_morador", "manha", "tarde", "noite", "atualizado_em"]])]:
        try:
            ws = sheet.worksheet(title)
        except WorksheetNotFound:
            ws = sheet.add_worksheet(title=title, rows=100, cols=10)
        if not ws.get_all_values():
            ws.append_rows(data)
    return sheet.worksheet("tab_moradores").get_all_records(), \
        sheet.worksheet("tab_tarefas").get_all_records(), \
        sheet.worksheet("tab_historico").get_all_records(), \
        sheet.worksheet("tab_presencas").get_all_records()


def records_from_values(values):
    """Helper to parse raw API rows into dictionaries locally."""
    if not values or len(values) < 2: return []
    headers = values[0]
    return [dict(zip(headers, row + [''] * (len(headers) - len(row)))) for row in values[1:]]


def get_data_batch():
    """ULTRA-OPTIMIZED: Fetches all database tabs in exactly ONE single API call."""
    client = get_google_sheets_client()
    if not client: return None, [], [], [], []
    sheet = client.open_by_key(SHEET_ID)
    try:
        res = sheet.values_batch_get(['tab_moradores!A:Z', 'tab_tarefas!A:Z', 'tab_historico!A:Z', 'tab_presencas!A:Z'])
        vr = res.get('valueRanges', [])
        return (sheet,
                records_from_values(vr[0].get('values', [])),
                records_from_values(vr[1].get('values', [])),
                records_from_values(vr[2].get('values', [])),
                records_from_values(vr[3].get('values', [])))
    except Exception:
        m, t, h, p = setup_database_if_needed(sheet)
        return sheet, m, t, h, p


def save_presences(sheet, presencas_to_update):
    """Updates or inserts presence rows in tab_presencas."""
    ws = sheet.worksheet("tab_presencas")
    all_rows = ws.get_all_values()
    headers = ["data", "id_morador", "manha", "tarde", "noite", "atualizado_em"]
    if not all_rows:
        all_rows = [headers]

    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    index_map = {}
    for idx, row in enumerate(all_rows[1:], start=1):
        if len(row) >= 2:
            index_map[(str(row[0]), str(row[1]))] = idx

    for p in presencas_to_update:
        key = (str(p['data']), str(p['id_morador']))
        row_data = [
            str(p['data']),
            str(p['id_morador']),
            "TRUE" if p.get('manha') in [True, 'TRUE', 'true', 1, '1'] else "FALSE",
            "TRUE" if p.get('tarde') in [True, 'TRUE', 'true', 1, '1'] else "FALSE",
            "TRUE" if p.get('noite') in [True, 'TRUE', 'true', 1, '1'] else "FALSE",
            now_str
        ]
        if key in index_map:
            all_rows[index_map[key]] = row_data
        else:
            index_map[key] = len(all_rows)
            all_rows.append(row_data)

    ws.clear()
    ws.update(range_name='A1', values=all_rows)


def calculate_days_diff(date_str, today_date):
    parsed = parse_date_safe(date_str)
    if not parsed:
        return 999
    return (today_date - parsed).days


def is_task_due(task, history_records, today_date):
    if not task: return False
    task_id, periodicity = str(task['id']), str(task['periodicidade'])
    if periodicity == 'daily': return True

    weekday = today_date.weekday()
    matching = [
        (parse_date_safe(r.get('data')), r)
        for r in history_records
        if str(r.get('id_tarefa')) == task_id and parse_date_safe(r.get('data')) is not None
    ]
    last_exec_date = max((d for d, _ in matching), default=None)

    if not last_exec_date:
        if periodicity == 'midweek': return weekday in [2, 3]
        if periodicity == 'weekend': return weekday in [5, 6]
        return True

    days = (today_date - last_exec_date).days
    if periodicity == 'every_2_days' and days >= 2: return True
    if periodicity == 'every_3_days' and days >= 3: return True
    if periodicity == 'thrice_weekly' and days >= 2: return True
    if periodicity == 'twice_weekly' and days >= 3: return True
    if periodicity in ['weekly', 'weekly_when_dirty'] and days >= 7: return True
    if periodicity == 'biweekly' and days >= 14: return True
    if periodicity == 'midweek' and weekday in [2, 3] and days >= 4: return True
    if periodicity == 'weekend' and weekday in [5, 6] and days >= 4: return True
    return False


def get_task_depth(task_id, tasks_dict, current_depth=0):
    task = tasks_dict.get(task_id)
    if not task or not task.get('depende_de'): return current_depth
    return get_task_depth(task['depende_de'], tasks_dict, current_depth + 1)


def get_due_tasks_list(tarefas, historico, target_date):
    tarefas_dict = {str(t['id']): t for t in tarefas}
    due = [
        t for t in tarefas
        if is_task_due(t, historico, target_date) or
        ('after_sweeping' in str(t.get('periodicidade', '')) and is_task_due(tarefas_dict.get('T15'), historico, target_date))
    ]
    return due


def build_presence_day(day_date, resident_id, presencas, today_date):
    d_str = day_date.isoformat()
    pres = next((p for p in presencas if str(p.get('id_morador')) == resident_id and str(p.get('data')) == d_str), None)
    manha_val = str(pres.get('manha', 'FALSE')).upper() == 'TRUE' if pres else False
    tarde_val = str(pres.get('tarde', 'FALSE')).upper() == 'TRUE' if pres else False
    noite_val = str(pres.get('noite', 'FALSE')).upper() == 'TRUE' if pres else False
    has_resp = pres is not None

    return {
        'data': d_str,
        'dia_nome': DIAS_SEMANA[day_date.weekday()],
        'dia_abrev': DIAS_SEMANA_ABREV[day_date.weekday()],
        'data_curta': day_date.strftime('%d/%m'),
        'is_today': day_date == today_date,
        'is_tomorrow': day_date == (today_date + timedelta(days=1)),
        'manha': manha_val,
        'tarde': tarde_val,
        'noite': noite_val,
        'respondido': has_resp,
        'estara_fora': has_resp and not (manha_val or tarde_val or noite_val)
    }


def compute_fairness_stats(moradores, tarefas, historico, today_date):
    tarefa_dict = {str(t['id']): t for t in tarefas}
    stats = {}
    for m in moradores:
        em = enrich_resident(m)
        stats[em['id']] = {
            **em,
            'points_7d': 0,
            'done_7d': 0,
            'total_7d': 0,
            'points_today': 0
        }

    cutoff = today_date - timedelta(days=6)
    for r in historico:
        r_date = parse_date_safe(r.get('data'))
        if not r_date or r_date < cutoff or r_date > today_date:
            continue
        m_id = str(r.get('id_morador'))
        t_id = str(r.get('id_tarefa'))
        if m_id not in stats:
            continue
        task_obj = tarefa_dict.get(t_id)
        peso = int(task_obj['peso']) if task_obj and str(task_obj.get('peso', '')).isdigit() else 0
        is_done = str(r.get('concluido', 'FALSE')).upper() == 'TRUE'

        stats[m_id]['total_7d'] += 1
        if is_done:
            stats[m_id]['done_7d'] += 1
            stats[m_id]['points_7d'] += peso
        if r_date == today_date:
            stats[m_id]['points_today'] += peso

    max_pts = max((s['points_7d'] for s in stats.values()), default=1) or 1
    result = []
    for s in stats.values():
        s['pct_bar'] = round((s['points_7d'] / max_pts) * 100)
        s['completion_rate'] = round((s['done_7d'] / s['total_7d']) * 100) if s['total_7d'] else 0
        result.append(s)

    result.sort(key=lambda x: (-x['points_7d'], -x['done_7d']))
    return result


@app.route("/", methods=["GET"])
def index():
    if not CREDS_JSON: return "Configuração GOOGLE_SERVICE_ACCOUNT_JSON vazia.", 500

    resident_id = session.get("resident_id")
    if resident_id:
        return redirect(url_for('profile'))

    return redirect(url_for('profiles'))


@app.route("/profiles", methods=["GET"])
def profiles():
    sheet, moradores, tarefas, historico, presencas = get_data_batch()
    if not sheet: return "Erro de Conexão Google Sheets.", 500

    today = datetime.now().date()
    today_str = today.isoformat()
    tomorrow_str = (today + timedelta(days=1)).isoformat()

    today_assignments = [r for r in historico if str(r.get('data')) == today_str]
    tasks_generated_today = len(today_assignments) > 0
    total_house_today = len(today_assignments)
    done_house_today = sum(1 for r in today_assignments if str(r.get('concluido', 'FALSE')).upper() == 'TRUE')

    enriched_moradores = []
    for m in moradores:
        em = enrich_resident(m)
        m_id = em['id']
        my_today = [r for r in today_assignments if str(r.get('id_morador')) == m_id]
        my_done = sum(1 for r in my_today if str(r.get('concluido', 'FALSE')).upper() == 'TRUE')

        tomorrow_pres = next((p for p in presencas if str(p.get('id_morador')) == m_id and str(p.get('data')) == tomorrow_str), None)
        today_pres = next((p for p in presencas if str(p.get('id_morador')) == m_id and str(p.get('data')) == today_str), None)

        em['today_total'] = len(my_today)
        em['today_done'] = my_done
        em['tomorrow_confirmed'] = tomorrow_pres is not None
        em['today_confirmed'] = today_pres is not None
        enriched_moradores.append(em)

    return render_template(
        "index.html",
        view="profiles",
        residents=enriched_moradores,
        tasks_generated_today=tasks_generated_today,
        total_house_today=total_house_today,
        done_house_today=done_house_today,
        today_display=format_date_long(today)
    )


@app.route("/select-profile/<resident_id>", methods=["GET", "POST"])
def select_profile(resident_id):
    session["resident_id"] = str(resident_id)
    return redirect(url_for('profile'))


@app.route("/switch-profile", methods=["GET"])
def switch_profile():
    session.pop("resident_id", None)
    return redirect(url_for('profiles'))


@app.route("/profile", methods=["GET"])
def profile():
    resident_id = session.get("resident_id")
    if not resident_id:
        return redirect(url_for('profiles'))

    sheet, moradores, tarefas, historico, presencas = get_data_batch()
    if not sheet: return "Erro de Conexão Google Sheets.", 500

    enriched_moradores = [enrich_resident(m) for m in moradores]
    current_resident = next((m for m in enriched_moradores if m['id'] == resident_id), None)
    if not current_resident:
        session.pop("resident_id", None)
        return redirect(url_for('profiles'))

    today = datetime.now().date()
    today_str = today.isoformat()
    today_display = format_date_long(today)

    tarefa_dict = {str(t['id']): t for t in tarefas}
    morador_dict = {str(m['id']): str(m['nome']).strip() for m in moradores}

    today_assignments = [r for r in historico if str(r.get('data')) == today_str]
    tasks_generated_today = len(today_assignments) > 0
    assignee_by_task_today = {str(r.get('id_tarefa')): str(r.get('id_morador')) for r in today_assignments}

    my_tasks = []
    my_score_today = 0
    my_completed_tasks = 0

    for assign in today_assignments:
        m_id = str(assign.get('id_morador'))
        t_id = str(assign.get('id_tarefa'))
        if m_id == resident_id:
            task_obj = tarefa_dict.get(t_id)
            if task_obj:
                is_done = str(assign.get('concluido', 'FALSE')).upper() == 'TRUE'
                peso = int(task_obj['peso']) if str(task_obj['peso']).isdigit() else 0
                my_score_today += peso
                if is_done: my_completed_tasks += 1

                dep_id = str(task_obj.get('depende_de', '')).strip()
                dep_info = None
                if dep_id and dep_id in tarefa_dict:
                    parent_task = tarefa_dict[dep_id]
                    parent_person_id = assignee_by_task_today.get(dep_id)
                    parent_person = morador_dict.get(parent_person_id, '') if parent_person_id else ''
                    if parent_person_id == resident_id:
                        dep_info = f"Após você: {parent_task['nome_tarefa']}"
                    elif parent_person:
                        dep_info = f"Após {parent_person}: {parent_task['nome_tarefa']}"

                per_key = str(task_obj.get('periodicidade', 'daily'))
                per_label = PERIODICITY_LABELS.get(per_key, ('Periódica', 1))[0]

                my_tasks.append({
                    'id_tarefa': t_id,
                    'tarefa': task_obj['nome_tarefa'],
                    'turno': task_obj['turno_momento'],
                    'peso': peso,
                    'concluido': is_done,
                    'dep_info': dep_info,
                    'periodicidade': per_label
                })

    today_info = build_presence_day(today, resident_id, presencas, today)
    week_days = [build_presence_day(today + timedelta(days=i), resident_id, presencas, today) for i in range(1, 8)]
    tomorrow_info = week_days[0]

    house_today_presence = []
    for em in enriched_moradores:
        p_today = build_presence_day(today, em['id'], presencas, today)
        house_today_presence.append({**em, **p_today})

    return render_template(
        "index.html",
        view="profile",
        morador=current_resident,
        residents=enriched_moradores,
        other_residents=[m for m in enriched_moradores if m['id'] != resident_id],
        today_str=today_str,
        today_display=today_display,
        today_info=today_info,
        my_tasks=my_tasks,
        my_score_today=my_score_today,
        my_completed_tasks=my_completed_tasks,
        tasks_generated_today=tasks_generated_today,
        tomorrow_info=tomorrow_info,
        week_days=week_days,
        house_today_presence=house_today_presence
    )


@app.route("/dashboard", methods=["GET"])
def dashboard():
    sheet, moradores, tarefas, historico, presencas = get_data_batch()
    if not sheet: return "Erro de Conexão Google Sheets.", 500

    enriched_moradores = [enrich_resident(m) for m in moradores]
    current_resident_id = session.get("resident_id")
    current_resident = next((m for m in enriched_moradores if m['id'] == current_resident_id), None)

    today = datetime.now().date()
    today_str = today.isoformat()
    today_display = format_date_long(today)
    today_assignments = [r for r in historico if str(r.get('data')) == today_str]

    if today_assignments:
        tarefa_dict = {str(t['id']): t for t in tarefas}
        morador_dict = {str(m['id']): str(m['nome']).strip() for m in moradores}
        color_by_id = {m['id']: m['color'] for m in enriched_moradores}
        soft_by_id = {m['id']: m['color_soft'] for m in enriched_moradores}

        dashboard_data = {
            'weights': {
                str(m['id']): {
                    'id': m['id'],
                    'nome': m['nome'],
                    'score': 0,
                    'done_count': 0,
                    'total_count': 0,
                    'initial': m['initial'],
                    'color': m['color'],
                    'color_soft': m['color_soft']
                } for m in enriched_moradores
            },
            'periods': {'Manhã': [], 'Tarde': [], 'Noite': [], 'Horário Livre': []}
        }

        total_tasks = 0
        completed_tasks = 0

        for assign in today_assignments:
            t_id, m_id = str(assign.get('id_tarefa')), str(assign.get('id_morador'))
            task_obj = tarefa_dict.get(t_id)
            if not task_obj: continue

            turno = task_obj['turno_momento']
            if turno == 'manha': group = 'Manhã'
            elif turno == 'tarde': group = 'Tarde'
            elif turno == 'noite': group = 'Noite'
            else: group = 'Horário Livre'

            is_done = str(assign.get('concluido', 'FALSE')).upper() == 'TRUE'
            total_tasks += 1
            if is_done: completed_tasks += 1

            dashboard_data['periods'][group].append({
                'id_tarefa': t_id,
                'tarefa': task_obj['nome_tarefa'],
                'morador': morador_dict.get(m_id, "Desconhecido"),
                'morador_id': m_id,
                'morador_color': color_by_id.get(m_id, '#2563EB'),
                'morador_soft': soft_by_id.get(m_id, '#EFF6FF'),
                'peso': task_obj['peso'],
                'concluido': is_done
            })

            if m_id in dashboard_data['weights']:
                dashboard_data['weights'][m_id]['total_count'] += 1
                if is_done:
                    dashboard_data['weights'][m_id]['done_count'] += 1
                try:
                    dashboard_data['weights'][m_id]['score'] += int(task_obj['peso'])
                except ValueError:
                    pass

        active_weights = {k: v for k, v in dashboard_data['weights'].items() if v['score'] > 0}
        return render_template(
            "index.html",
            view="dashboard",
            generated=True,
            dashboard=dashboard_data,
            weights=active_weights,
            total_tasks=total_tasks,
            completed_tasks=completed_tasks,
            morador=current_resident,
            residents=enriched_moradores,
            today_str=today_str,
            today_display=today_display
        )
    else:
        today_presences = [p for p in presencas if str(p.get('data')) == today_str]
        confirmed_ids = {str(p['id_morador']) for p in today_presences}
        pre_selected = {
            'manha': [str(p['id_morador']) for p in today_presences if str(p.get('manha', '')).upper() == 'TRUE'],
            'tarde': [str(p['id_morador']) for p in today_presences if str(p.get('tarde', '')).upper() == 'TRUE'],
            'noite': [str(p['id_morador']) for p in today_presences if str(p.get('noite', '')).upper() == 'TRUE']
        }

        due_preview = get_due_tasks_list(tarefas, historico, today)

        return render_template(
            "index.html",
            view="dashboard",
            generated=False,
            residents=enriched_moradores,
            pre_selected=pre_selected,
            confirmed_ids=confirmed_ids,
            due_preview=due_preview,
            morador=current_resident,
            today_str=today_str,
            today_display=today_display
        )


@app.route("/radar", methods=["GET"])
def radar():
    sheet, moradores, tarefas, historico, presencas = get_data_batch()
    if not sheet: return "Erro de Conexão Google Sheets.", 500

    enriched_moradores = [enrich_resident(m) for m in moradores]
    current_resident_id = session.get("resident_id")
    current_resident = next((m for m in enriched_moradores if m['id'] == current_resident_id), None)

    today = datetime.now().date()
    today_str = today.isoformat()
    today_display = format_date_long(today)

    morador_map = {m['id']: m for m in enriched_moradores}
    fairness_stats = compute_fairness_stats(moradores, tarefas, historico, today)

    tarefas_dict = {str(t['id']): t for t in tarefas}
    task_radar = []
    for t in tarefas:
        t_id = str(t['id'])
        per_key = str(t.get('periodicidade', 'daily'))
        if per_key == 'daily':
            continue

        per_label, interval_days = PERIODICITY_LABELS.get(per_key, ('Periódica', 7))
        matching = [
            (parse_date_safe(r.get('data')), r)
            for r in historico
            if str(r.get('id_tarefa')) == t_id and parse_date_safe(r.get('data')) is not None
        ]
        matching.sort(key=lambda x: x[0], reverse=True)

        last_date, last_rec = matching[0] if matching else (None, None)
        last_person = morador_map.get(str(last_rec.get('id_morador'))) if last_rec else None

        is_due_now = is_task_due(t, historico, today) or (
            'after_sweeping' in per_key and is_task_due(tarefas_dict.get('T15'), historico, today)
        )

        if last_date is None:
            days_ago = None
            due_label = "Vence hoje" if is_due_now else "Aguardando dia"
            due_badge = "due" if is_due_now else "ok"
        else:
            days_ago = (today - last_date).days
            if days_ago == 0:
                due_label = "Na escala de hoje"
                due_badge = "done"
            elif is_due_now:
                due_label = "Vence hoje"
                due_badge = "due"
            else:
                remaining = max(1, interval_days - days_ago)
                due_label = f"Em {remaining} dia" if remaining == 1 else f"Em {remaining} dias"
                due_badge = "ok"

        task_radar.append({
            'id': t_id,
            'nome': t['nome_tarefa'],
            'periodicidade': per_label,
            'peso': t['peso'],
            'last_date_str': last_date.strftime('%d/%m') if last_date else '—',
            'days_ago': days_ago,
            'last_person': last_person,
            'due_label': due_label,
            'due_badge': due_badge
        })

    presence_matrix = []
    for i in range(0, 5):
        day = today + timedelta(days=i)
        day_residents = []
        for em in enriched_moradores:
            p = build_presence_day(day, em['id'], presencas, today)
            day_residents.append({**em, **p})
        presence_matrix.append({
            'data': day.isoformat(),
            'dia_nome': 'Hoje' if i == 0 else ('Amanhã' if i == 1 else DIAS_SEMANA_ABREV[day.weekday()]),
            'data_curta': day.strftime('%d/%m'),
            'residents': day_residents
        })

    return render_template(
        "index.html",
        view="radar",
        morador=current_resident,
        residents=enriched_moradores,
        fairness_stats=fairness_stats,
        task_radar=task_radar,
        presence_matrix=presence_matrix,
        today_str=today_str,
        today_display=today_display
    )


@app.route("/api/presence", methods=["POST"])
def api_presence():
    data = request.json or {}
    m_id = str(data.get("id_morador") or session.get("resident_id") or "")
    if not m_id:
        return jsonify({"status": "error", "message": "Morador não identificado"}), 400

    days = data.get("days", [])
    if not days:
        return jsonify({"status": "error", "message": "Nenhum dia enviado"}), 400

    records = []
    for d in days:
        records.append({
            "data": str(d.get("data")),
            "id_morador": m_id,
            "manha": d.get("manha", False),
            "tarde": d.get("tarde", False),
            "noite": d.get("noite", False)
        })

    client = get_google_sheets_client()
    sheet = client.open_by_key(SHEET_ID)
    save_presences(sheet, records)
    return jsonify({"status": "success", "message": "Presenças salvas com sucesso!"})


@app.route("/api/reassign", methods=["POST"])
def api_reassign():
    data = request.json or {}
    task_id = str(data.get("task_id") or "")
    new_resident_id = str(data.get("new_resident_id") or "")
    if not task_id or not new_resident_id:
        return jsonify({"status": "error", "message": "Dados incompletos"}), 400

    today_str = datetime.now().date().isoformat()
    client = get_google_sheets_client()
    sheet = client.open_by_key(SHEET_ID)
    ws_historico = sheet.worksheet("tab_historico")
    all_records = ws_historico.get_all_values()

    for i, row in enumerate(all_records):
        if len(row) >= 3 and row[0] == today_str and row[1] == task_id:
            ws_historico.update_cell(i + 1, 3, new_resident_id)
            return jsonify({"status": "success", "new_resident_id": new_resident_id})

    return jsonify({"status": "error", "message": "Tarefa não encontrada na escala de hoje"}), 404


@app.route("/generate", methods=["POST"])
def generate():
    present_manha = request.form.getlist('manha')
    present_tarde = request.form.getlist('tarde')
    present_noite = request.form.getlist('noite')

    all_present_set = set(present_manha + present_tarde + present_noite)
    if not all_present_set:
        flash("Selecione pelo menos um morador em um dos turnos.")
        return redirect(url_for('dashboard'))

    sheet, moradores, tarefas, historico, presencas = get_data_batch()
    today = datetime.now().date()
    today_str = today.isoformat()

    if any(str(r.get('data')) == today_str for r in historico):
        flash("As tarefas de hoje já foram geradas! Clique em Refazer Distribuição se quiser alterar.")
        return redirect(url_for('dashboard'))

    today_sync = []
    for m in moradores:
        mid = str(m['id'])
        today_sync.append({
            'data': today_str,
            'id_morador': mid,
            'manha': mid in present_manha,
            'tarde': mid in present_tarde,
            'noite': mid in present_noite
        })
    save_presences(sheet, today_sync)

    tarefas_dict = {str(t['id']): t for t in tarefas}
    due_tasks = get_due_tasks_list(tarefas, historico, today)

    for t in due_tasks:
        t['depth'] = get_task_depth(t['id'], tarefas_dict)
        t['parsed_weight'] = int(t['peso']) if str(t['peso']).isdigit() else 0
    due_tasks.sort(key=lambda x: (x['depth'], -x['parsed_weight']))

    daily_weights = {m_id: 0 for m_id in all_present_set}
    today_assignments = {}

    last_assignee_map = {}
    for t in tarefas:
        for r in reversed(historico):
            if str(r.get('id_tarefa')) == str(t['id']):
                last_assignee_map[str(t['id'])] = str(r.get('id_morador'))
                break

    new_history_rows = []

    for task in due_tasks:
        task_id = str(task['id'])
        turno = str(task['turno_momento'])

        if turno == 'manha':
            candidates = list(present_manha)
        elif turno == 'tarde':
            candidates = list(present_tarde)
        elif turno == 'noite':
            candidates = list(present_noite)
        else:
            candidates = list(all_present_set)

        if not candidates: continue

        original_candidates = list(candidates)

        depende_de = str(task.get('depende_de', '')).strip()
        restricao_pessoa = str(task.get('restricao_pessoa', '')).strip()

        if depende_de and depende_de != 'None':
            parent_assignee = today_assignments.get(depende_de)
            if parent_assignee:
                if restricao_pessoa == 'same_person' and parent_assignee in candidates:
                    candidates = [parent_assignee]
                elif restricao_pessoa == 'different_person' and parent_assignee in candidates:
                    candidates.remove(parent_assignee)
            else:
                continue

        last_assignee = last_assignee_map.get(task_id)
        if last_assignee and last_assignee in candidates and len(candidates) > 1:
            candidates.remove(last_assignee)

        if not candidates: candidates = original_candidates

        min_weight = min([daily_weights[c] for c in candidates])
        best_candidates = [c for c in candidates if daily_weights[c] == min_weight]
        selected_resident = random.choice(best_candidates)

        today_assignments[task_id] = selected_resident
        daily_weights[selected_resident] += task['parsed_weight']

        new_history_rows.append([today_str, task_id, selected_resident, "FALSE"])

    if new_history_rows:
        ws_historico = sheet.worksheet("tab_historico")
        ws_historico.append_rows(new_history_rows)

    return redirect(url_for('dashboard'))


@app.route("/toggle", methods=["POST"])
def toggle_status():
    data = request.json
    task_id = data.get('task_id')
    today_str = datetime.now().date().isoformat()

    client = get_google_sheets_client()
    sheet = client.open_by_key(SHEET_ID)
    ws_historico = sheet.worksheet("tab_historico")
    all_records = ws_historico.get_all_values()

    for i, row in enumerate(all_records):
        if len(row) >= 3 and row[0] == today_str and row[1] == task_id:
            current_status = row[3] if len(row) > 3 else "FALSE"
            new_status = "FALSE" if current_status == "TRUE" else "TRUE"
            ws_historico.update_cell(i + 1, 4, new_status)
            return jsonify({"status": "success", "new_state": new_status})

    return jsonify({"status": "error"}), 404


@app.route("/reset", methods=["POST"])
def reset_distribution():
    client = get_google_sheets_client()
    sheet = client.open_by_key(SHEET_ID)
    ws_historico = sheet.worksheet("tab_historico")

    today_str = datetime.now().date().isoformat()
    all_records = ws_historico.get_all_values()
    if not all_records: return redirect(url_for('dashboard'))

    kept_rows = [all_records[0]]
    for row in all_records[1:]:
        if len(row) > 0 and row[0] != today_str: kept_rows.append(row)

    ws_historico.clear()
    ws_historico.update(range_name="A1", values=kept_rows)
    return redirect(url_for('dashboard'))


if __name__ == "__main__":
    app.run(debug=True)
