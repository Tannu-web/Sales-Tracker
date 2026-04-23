from flask import Flask, render_template, request, redirect, url_for, session, jsonify, flash
import openpyxl
from datetime import datetime, date, timedelta
import os
import copy

app = Flask(__name__)
app.secret_key = 'sales_tracker_secret_2024'

EXCEL_PATH = os.path.join(os.path.dirname(__file__), 'Sales_Prospecting_Sheet.xlsx')

EXCEL_ORIGIN = date(1899, 12, 30)

def excel_date_to_date(val):
    if val is None or val == '' or val == '-':
        return None
    if isinstance(val, (datetime, date)):
        return val if isinstance(val, date) else val.date()
    try:
        n = float(val)
        return EXCEL_ORIGIN + timedelta(days=int(n))
    except:
        return None

def date_to_excel(d):
    if d is None:
        return None
    if isinstance(d, str):
        try:
            d = datetime.strptime(d, '%Y-%m-%d').date()
        except:
            return None
    return (d - EXCEL_ORIGIN).days

def load_users():
    wb = openpyxl.load_workbook(EXCEL_PATH, read_only=True)
    ws = wb['Users']
    users = []
    for i, row in enumerate(ws.iter_rows(values_only=True)):
        if i == 0: continue
        if row[0]:
            users.append({
                'name': str(row[0]).strip(),
                'email': str(row[1]).strip(),
                'password': str(row[2]).strip().replace('.0',''),
                'role': str(row[3]).strip()
            })
    wb.close()
    return users

def load_prospects():
    wb = openpyxl.load_workbook(EXCEL_PATH, read_only=True)
    ws = wb['Sale Prospecting Sheet']
    prospects = []
    headers = None
    for i, row in enumerate(ws.iter_rows(values_only=True)):
        if i == 0:
            headers = row
            continue
        if not row[0] and not row[1]:
            continue
        if row[0] is None:
            continue
        lmd = excel_date_to_date(row[6])
        nmd = excel_date_to_date(row[7])
        p = {
            'id': int(float(row[0])) if row[0] else None,
            'name': str(row[1]).strip() if row[1] else '',
            'phone': str(row[2]).replace('.0','').strip() if row[2] else '',
            'email': str(row[3]).strip() if row[3] else '',
            'profile': str(row[4]).strip() if row[4] else '',
            'status': str(row[5]).strip() if row[5] else '',
            'last_meet_date': lmd.strftime('%Y-%m-%d') if lmd else '',
            'next_followup_date': nmd.strftime('%Y-%m-%d') if nmd else '',
            'days_since_last_meet': str(row[8]).replace('.0','').strip() if row[8] else '',
            'remarks': str(row[9]).strip() if row[9] else '',
            'product': str(row[10]).strip() if row[10] else '',
            'address': str(row[11]).strip() if row[11] else '',
            'area': str(row[12]).strip() if row[12] else '',
            'source': str(row[13]).strip() if row[13] else '',
            'rm': str(row[14]).strip() if row[14] else '',
            'rm_phone': str(row[15]).replace('.0','').strip() if row[15] else '',
            'rm_email': str(row[16]).strip() if row[16] else '',
            'joint_meet': str(row[17]).strip() if row[17] else '',
        }
        prospects.append(p)
    wb.close()
    return prospects

def save_prospect(prospect, is_new=False):
    wb = openpyxl.load_workbook(EXCEL_PATH)
    ws = wb['Sale Prospecting Sheet']
    
    lmd_excel = date_to_excel(prospect.get('last_meet_date') or None)
    nfd_excel = date_to_excel(prospect.get('next_followup_date') or None)
    
    today = date.today()
    days_since = ''
    if prospect.get('last_meet_date'):
        try:
            lmd = datetime.strptime(prospect['last_meet_date'], '%Y-%m-%d').date()
            days_since = (today - lmd).days
        except:
            pass

    if is_new:
        # Find max id
        max_id = 0
        for row in ws.iter_rows(min_row=2, values_only=True):
            if row[0] and str(row[0]).replace('.0','').strip().isdigit():
                max_id = max(max_id, int(float(row[0])))
        new_id = max_id + 1
        prospect['id'] = new_id
        ws.append([
            new_id,
            prospect.get('name',''),
            prospect.get('phone',''),
            prospect.get('email',''),
            prospect.get('profile',''),
            prospect.get('status',''),
            lmd_excel,
            nfd_excel,
            days_since,
            prospect.get('remarks',''),
            prospect.get('product',''),
            prospect.get('address',''),
            prospect.get('area',''),
            prospect.get('source',''),
            prospect.get('rm',''),
            prospect.get('rm_phone',''),
            prospect.get('rm_email',''),
            prospect.get('joint_meet',''),
        ])
    else:
        # Update existing row
        for row in ws.iter_rows(min_row=2):
            cell_id = row[0].value
            if cell_id and int(float(cell_id)) == int(prospect['id']):
                row[1].value = prospect.get('name','')
                row[2].value = prospect.get('phone','')
                row[3].value = prospect.get('email','')
                row[4].value = prospect.get('profile','')
                row[5].value = prospect.get('status','')
                row[6].value = lmd_excel
                row[7].value = nfd_excel
                row[8].value = days_since
                row[9].value = prospect.get('remarks','')
                row[10].value = prospect.get('product','')
                row[11].value = prospect.get('address','')
                row[12].value = prospect.get('area','')
                row[13].value = prospect.get('source','')
                row[14].value = prospect.get('rm','')
                row[15].value = prospect.get('rm_phone','')
                row[16].value = prospect.get('rm_email','')
                row[17].value = prospect.get('joint_meet','')
                break
    
    wb.save(EXCEL_PATH)
    wb.close()
    return prospect.get('id')

# ---- Routes ----

@app.route('/')
def index():
    return redirect(url_for('login'))

@app.route('/login', methods=['GET','POST'])
def login():
    if request.method == 'POST':
        role_type = request.form.get('role_type')
        email = request.form.get('email','').strip()
        password = request.form.get('password','').strip()
        
        users = load_users()
        user = None
        for u in users:
            if u['email'].lower() == email.lower() and u['password'] == password:
                if role_type == 'owner' and u['role'] == 'Owner':
                    user = u
                elif role_type == 'admin' and u['role'] == 'Admin':
                    user = u
                elif role_type == 'user' and u['role'] == 'User':
                    user = u
                break
        
        if user:
            session['user'] = user
            return redirect(url_for('dashboard'))
        else:
            return jsonify({'error': 'Unauthorized Access! Invalid credentials or role mismatch.'}), 401
    
    return render_template('login.html')

@app.route('/logout')
def logout():
    session.clear()
    return redirect(url_for('login'))

@app.route('/dashboard')
def dashboard():
    if 'user' not in session:
        return redirect(url_for('login'))
    user = session['user']
    prospects = load_prospects()
    
    if user['role'] == 'User':
        prospects = [p for p in prospects if p['rm_email'].lower() == user['email'].lower()]
    
    today = date.today().strftime('%Y-%m-%d')
    tomorrow = (date.today() + timedelta(days=1)).strftime('%Y-%m-%d')
    next7 = (date.today() + timedelta(days=7)).strftime('%Y-%m-%d')
    
    today_fu = [p for p in prospects if p['next_followup_date'] == today]
    tomorrow_fu = [p for p in prospects if p['next_followup_date'] == tomorrow]
    next7_fu = [p for p in prospects if today < p['next_followup_date'] <= next7]
    missed_fu = [p for p in prospects if p['next_followup_date'] and p['next_followup_date'] < today and p['status'] not in ['Closed']]
    over30_fu = [p for p in prospects if p['last_meet_date'] and (date.today() - datetime.strptime(p['last_meet_date'], '%Y-%m-%d').date()).days > 30]
    
    stats = {
        'total': len(prospects),
        'today_fu': len(today_fu),
        'missed': len(missed_fu),
        'closed': len([p for p in prospects if p['status'] == 'Closed']),
    }
    
    return render_template('dashboard.html', user=user, stats=stats, prospects=prospects[:5])

@app.route('/prospects')
def prospects_list():
    if 'user' not in session:
        return redirect(url_for('login'))
    user = session['user']
    prospects = load_prospects()
    
    if user['role'] == 'User':
        prospects = [p for p in prospects if p['rm_email'].lower() == user['email'].lower()]
    
    # Filters
    status_filter = request.args.get('status','')
    product_filter = request.args.get('product','')
    area_filter = request.args.get('area','')
    rm_filter = request.args.get('rm','')
    search = request.args.get('search','')
    
    if status_filter:
        prospects = [p for p in prospects if p['status'] == status_filter]
    if product_filter:
        prospects = [p for p in prospects if p['product'] == product_filter]
    if area_filter:
        prospects = [p for p in prospects if p['area'] == area_filter]
    if rm_filter and user['role'] != 'User':
        prospects = [p for p in prospects if p['rm'] == rm_filter]
    if search:
        s = search.lower()
        prospects = [p for p in prospects if s in p['name'].lower() or s in p['email'].lower() or s in p['phone']]
    
    all_prospects = load_prospects()
    statuses = list(set(p['status'] for p in all_prospects if p['status']))
    products = list(set(p['product'] for p in all_prospects if p['product']))
    areas = list(set(p['area'] for p in all_prospects if p['area']))
    rms = list(set(p['rm'] for p in all_prospects if p['rm']))
    
    return render_template('prospects.html', user=user, prospects=prospects,
                           statuses=statuses, products=products, areas=areas, rms=rms,
                           today=date.today().strftime('%Y-%m-%d'),
                           filters={'status':status_filter,'product':product_filter,'area':area_filter,'rm':rm_filter,'search':search})

@app.route('/prospect/new', methods=['GET','POST'])
def new_prospect():
    if 'user' not in session:
        return redirect(url_for('login'))
    user = session['user']
    
    if request.method == 'POST':
        data = request.form.to_dict()
        users = load_users()
        rm_user = next((u for u in users if u['name'] == user['name']), None)
        data['rm'] = user['name']
        data['rm_email'] = user['email']
        if rm_user:
            data['rm_phone'] = ''
        save_prospect(data, is_new=True)
        flash('Client added successfully!', 'success')
        return redirect(url_for('prospects_list'))
    
    return render_template('prospect_form.html', user=user, prospect=None, mode='new')

@app.route('/prospect/<int:pid>/edit', methods=['GET','POST'])
def edit_prospect(pid):
    if 'user' not in session:
        return redirect(url_for('login'))
    user = session['user']
    
    prospects = load_prospects()
    prospect = next((p for p in prospects if p['id'] == pid), None)
    
    if not prospect:
        flash('Prospect not found.', 'error')
        return redirect(url_for('prospects_list'))
    
    # Users can only edit their own
    if user['role'] == 'User' and prospect['rm_email'].lower() != user['email'].lower():
        flash('Unauthorized: You can only edit your own clients.', 'error')
        return redirect(url_for('prospects_list'))
    
    if request.method == 'POST':
        data = request.form.to_dict()
        data['id'] = pid
        data['rm'] = prospect['rm']
        data['rm_email'] = prospect['rm_email']
        data['rm_phone'] = prospect['rm_phone']
        save_prospect(data, is_new=False)
        flash('Client updated successfully!', 'success')
        return redirect(url_for('prospects_list'))
    
    return render_template('prospect_form.html', user=user, prospect=prospect, mode='edit')

@app.route('/followups')
def followups():
    if 'user' not in session:
        return redirect(url_for('login'))
    user = session['user']
    prospects = load_prospects()
    
    if user['role'] == 'User':
        prospects = [p for p in prospects if p['rm_email'].lower() == user['email'].lower()]
    
    view = request.args.get('view', 'today')
    from_date = request.args.get('from_date','')
    to_date = request.args.get('to_date','')
    
    today = date.today()
    today_str = today.strftime('%Y-%m-%d')
    tomorrow_str = (today + timedelta(days=1)).strftime('%Y-%m-%d')
    next7_str = (today + timedelta(days=7)).strftime('%Y-%m-%d')
    
    if view == 'today':
        filtered = [p for p in prospects if p['next_followup_date'] == today_str]
        title = "Today's Follow-ups"
    elif view == 'tomorrow':
        filtered = [p for p in prospects if p['next_followup_date'] == tomorrow_str]
        title = "Tomorrow's Follow-ups"
    elif view == 'next7':
        filtered = [p for p in prospects if today_str < p['next_followup_date'] <= next7_str]
        title = "Next 7 Days Follow-ups"
    elif view == 'missed':
        filtered = [p for p in prospects if p['next_followup_date'] and p['next_followup_date'] < today_str and p['status'] != 'Closed']
        title = "Missed Follow-ups"
    elif view == 'over30':
        filtered = [p for p in prospects if p['last_meet_date'] and (today - datetime.strptime(p['last_meet_date'], '%Y-%m-%d').date()).days > 30]
        title = "30+ Days No Meeting"
    elif view == 'range' and from_date and to_date:
        filtered = [p for p in prospects if from_date <= p['next_followup_date'] <= to_date]
        title = f"Follow-ups: {from_date} to {to_date}"
    else:
        filtered = []
        title = "Select a filter"
    
    return render_template('followups.html', user=user, prospects=filtered, view=view, title=title,
                           from_date=from_date, to_date=to_date, today_str=today.strftime('%Y-%m-%d'))

@app.route('/api/stats')
def api_stats():
    if 'user' not in session:
        return jsonify({'error': 'Unauthorized'}), 401
    user = session['user']
    prospects = load_prospects()
    if user['role'] == 'User':
        prospects = [p for p in prospects if p['rm_email'].lower() == user['email'].lower()]
    
    today = date.today().strftime('%Y-%m-%d')
    status_counts = {}
    for p in prospects:
        s = p['status'] or 'Unknown'
        status_counts[s] = status_counts.get(s, 0) + 1
    
    product_counts = {}
    for p in prospects:
        pr = p['product'] or 'Unknown'
        product_counts[pr] = product_counts.get(pr, 0) + 1
    
    return jsonify({'status_counts': status_counts, 'product_counts': product_counts})

if __name__ == '__main__':
    app.run(debug=True, port=5000)
