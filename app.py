from flask import Flask, render_template, request, redirect, url_for, session, jsonify, make_response
from flask_sqlalchemy import SQLAlchemy
from werkzeug.security import generate_password_hash, check_password_hash
from datetime import datetime, timedelta
from functools import wraps
from sqlalchemy.exc import SQLAlchemyError
from io import BytesIO
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
import os

app = Flask(__name__)
app.config['SECRET_KEY'] = 'family-ledger-secret-key-2024'
app.config['SQLALCHEMY_DATABASE_URI'] = 'sqlite:///ledger.db'
app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False
app.config['SQLALCHEMY_ENGINE_OPTIONS'] = {
    'pool_pre_ping': True,
    'connect_args': {'timeout': 30}
}

db = SQLAlchemy(app)

class User(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    username = db.Column(db.String(80), unique=True, nullable=False)
    password_hash = db.Column(db.String(120), nullable=False)
    ledger_id = db.Column(db.Integer, db.ForeignKey('ledger.id'))
    records = db.relationship('Record', backref='user', lazy=True)

class Ledger(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(100), default='家庭账本')
    invite_code = db.Column(db.String(20), unique=True, nullable=False)
    users = db.relationship('User', backref='ledger', lazy=True)
    records = db.relationship('Record', backref='ledger', lazy=True)
    categories = db.relationship('Category', backref='ledger', lazy=True)
    budgets = db.relationship('Budget', backref='ledger', lazy=True)
    recurring_bills = db.relationship('RecurringBill', backref='ledger', lazy=True)

class Category(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(50), nullable=False)
    type = db.Column(db.String(10), nullable=False)
    icon = db.Column(db.String(20), default='📁')
    is_default = db.Column(db.Boolean, default=False)
    ledger_id = db.Column(db.Integer, db.ForeignKey('ledger.id'), nullable=True)
    records = db.relationship('Record', backref='category', lazy=True)

class Record(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    amount = db.Column(db.Float, nullable=False)
    type = db.Column(db.String(10), nullable=False)
    note = db.Column(db.String(200))
    created_at = db.Column(db.DateTime, default=datetime.utcnow)
    user_id = db.Column(db.Integer, db.ForeignKey('user.id'), nullable=False)
    ledger_id = db.Column(db.Integer, db.ForeignKey('ledger.id'), nullable=False)
    category_id = db.Column(db.Integer, db.ForeignKey('category.id'), nullable=False)
    recurring_bill_id = db.Column(db.Integer, db.ForeignKey('recurring_bill.id'), nullable=True)

class Budget(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    amount = db.Column(db.Float, nullable=False)
    year = db.Column(db.Integer, nullable=False)
    month = db.Column(db.Integer, nullable=False)
    ledger_id = db.Column(db.Integer, db.ForeignKey('ledger.id'), nullable=False)
    created_at = db.Column(db.DateTime, default=datetime.utcnow)
    updated_at = db.Column(db.DateTime, default=datetime.utcnow, onupdate=datetime.utcnow)

class RecurringBill(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(100), nullable=False)
    amount = db.Column(db.Float, nullable=False)
    category_id = db.Column(db.Integer, db.ForeignKey('category.id'), nullable=False)
    day_of_month = db.Column(db.Integer, nullable=False, default=1)
    start_date = db.Column(db.DateTime, nullable=False)
    end_date = db.Column(db.DateTime, nullable=True)
    is_active = db.Column(db.Boolean, default=True)
    note = db.Column(db.String(200))
    ledger_id = db.Column(db.Integer, db.ForeignKey('ledger.id'), nullable=False)
    created_by = db.Column(db.Integer, db.ForeignKey('user.id'), nullable=False)
    created_at = db.Column(db.DateTime, default=datetime.utcnow)
    records = db.relationship('Record', backref='recurring_bill', lazy=True)
    category = db.relationship('Category', backref='recurring_bills', lazy=True)

def login_required(f):
    @wraps(f)
    def decorated_function(*args, **kwargs):
        if 'user_id' not in session:
            return redirect(url_for('login'))
        return f(*args, **kwargs)
    return decorated_function

def generate_invite_code():
    import random
    import string
    return ''.join(random.choices(string.ascii_uppercase + string.digits, k=6))

def init_global_categories():
    if Category.query.filter_by(is_default=True, ledger_id=None).count() == 0:
        default_expense = [
            ('餐饮', 'expense', '🍜'),
            ('购物', 'expense', '🛒'),
            ('交通', 'expense', '🚗'),
            ('娱乐', 'expense', '🎮'),
            ('医疗', 'expense', '💊'),
            ('教育', 'expense', '📚'),
            ('住房', 'expense', '🏠'),
            ('通讯', 'expense', '📱'),
            ('其他支出', 'expense', '💸'),
        ]
        default_income = [
            ('工资', 'income', '💰'),
            ('奖金', 'income', '🎁'),
            ('投资', 'income', '📈'),
            ('其他收入', 'income', '💵'),
        ]
        
        for name, type_, icon in default_expense + default_income:
            cat = Category(name=name, type=type_, icon=icon, is_default=True, ledger_id=None)
            db.session.add(cat)
        db.session.commit()

def copy_categories_to_ledger(ledger_id):
    default_cats = Category.query.filter_by(is_default=True, ledger_id=None).all()
    for cat in default_cats:
        new_cat = Category(
            name=cat.name,
            type=cat.type,
            icon=cat.icon,
            is_default=False,
            ledger_id=ledger_id
        )
        db.session.add(new_cat)
    db.session.commit()

def process_recurring_bills():
    today = datetime.now()
    ledgers = Ledger.query.all()
    
    for ledger in ledgers:
        bills = RecurringBill.query.filter_by(
            ledger_id=ledger.id,
            is_active=True
        ).all()
        
        for bill in bills:
            if bill.start_date > today:
                continue
            if bill.end_date and bill.end_date < today:
                continue
            
            existing = Record.query.filter(
                Record.recurring_bill_id == bill.id,
                Record.created_at >= datetime(today.year, today.month, 1),
                Record.created_at < datetime(today.year, today.month + 1, 1) if today.month < 12 else datetime(today.year + 1, 1, 1)
            ).first()
            
            if not existing and today.day >= bill.day_of_month:
                try:
                    record = Record(
                        amount=bill.amount,
                        type='expense',
                        note=f'{bill.name}（自动记账）',
                        user_id=bill.created_by,
                        ledger_id=ledger.id,
                        category_id=bill.category_id,
                        recurring_bill_id=bill.id
                    )
                    db.session.add(record)
                    db.session.commit()
                except SQLAlchemyError:
                    db.session.rollback()

@app.route('/')
def index():
    if 'user_id' in session:
        return redirect(url_for('dashboard'))
    return redirect(url_for('login'))

@app.route('/login', methods=['GET', 'POST'])
def login():
    if request.method == 'POST':
        username = request.form.get('username')
        password = request.form.get('password')
        
        user = User.query.filter_by(username=username).first()
        if user and check_password_hash(user.password_hash, password):
            session['user_id'] = user.id
            session['username'] = user.username
            return redirect(url_for('dashboard'))
        return render_template('login.html', error='用户名或密码错误')
    
    return render_template('login.html')

@app.route('/register', methods=['GET', 'POST'])
def register():
    if request.method == 'POST':
        username = request.form.get('username')
        password = request.form.get('password')
        invite_code = request.form.get('invite_code')
        
        if User.query.filter_by(username=username).first():
            return render_template('register.html', error='用户名已存在')
        
        try:
            if invite_code:
                ledger = Ledger.query.filter_by(invite_code=invite_code).first()
                if not ledger:
                    return render_template('register.html', error='邀请码无效')
            else:
                code = generate_invite_code()
                while Ledger.query.filter_by(invite_code=code).first():
                    code = generate_invite_code()
                ledger = Ledger(invite_code=code)
                db.session.add(ledger)
                db.session.flush()
                copy_categories_to_ledger(ledger.id)
            
            user = User(
                username=username,
                password_hash=generate_password_hash(password),
                ledger_id=ledger.id
            )
            db.session.add(user)
            db.session.commit()
            
            session['user_id'] = user.id
            session['username'] = user.username
            return redirect(url_for('dashboard'))
            
        except SQLAlchemyError as e:
            db.session.rollback()
            return render_template('register.html', error='注册失败，请重试')
    
    return render_template('register.html')

@app.route('/logout')
def logout():
    session.clear()
    return redirect(url_for('login'))

@app.route('/dashboard')
@login_required
def dashboard():
    user = User.query.get(session['user_id'])
    ledger = user.ledger
    users = ledger.users
    
    return render_template('dashboard.html', 
                         username=session['username'],
                         ledger=ledger,
                         users=users)

@app.route('/api/records', methods=['GET'])
@login_required
def get_records():
    user = User.query.get(session['user_id'])
    ledger_id = user.ledger_id
    
    month = request.args.get('month')
    if month:
        year, m = map(int, month.split('-'))
        start_date = datetime(year, m, 1)
        if m == 12:
            end_date = datetime(year + 1, 1, 1)
        else:
            end_date = datetime(year, m + 1, 1)
        records = Record.query.filter(
            Record.ledger_id == ledger_id,
            Record.created_at >= start_date,
            Record.created_at < end_date
        ).order_by(Record.created_at.desc()).all()
    else:
        records = Record.query.filter_by(ledger_id=ledger_id).order_by(Record.created_at.desc()).limit(50).all()
    
    result = []
    for r in records:
        result.append({
            'id': r.id,
            'amount': r.amount,
            'type': r.type,
            'note': r.note,
            'created_at': r.created_at.strftime('%Y-%m-%d %H:%M'),
            'user': r.user.username,
            'category': r.category.name,
            'category_icon': r.category.icon,
            'is_recurring': r.recurring_bill_id is not None
        })
    
    return jsonify(result)

@app.route('/api/records', methods=['POST'])
@login_required
def add_record():
    user = User.query.get(session['user_id'])
    data = request.get_json()
    
    try:
        category = Category.query.filter_by(
            id=data['category_id'],
            ledger_id=user.ledger_id
        ).first()
        
        if not category:
            return jsonify({'error': '无效的分类'}), 400
        
        record = Record(
            amount=float(data['amount']),
            type=category.type,
            note=data.get('note', ''),
            user_id=user.id,
            ledger_id=user.ledger_id,
            category_id=data['category_id']
        )
        db.session.add(record)
        db.session.commit()
        
        return jsonify({'success': True, 'id': record.id})
        
    except SQLAlchemyError as e:
        db.session.rollback()
        return jsonify({'error': '保存失败，请重试'}), 500

@app.route('/api/records/<int:record_id>', methods=['DELETE'])
@login_required
def delete_record(record_id):
    user = User.query.get(session['user_id'])
    
    try:
        record = Record.query.filter_by(id=record_id, ledger_id=user.ledger_id).first()
        
        if not record:
            return jsonify({'error': '记录不存在'}), 404
        
        db.session.delete(record)
        db.session.commit()
        
        return jsonify({'success': True})
        
    except SQLAlchemyError as e:
        db.session.rollback()
        return jsonify({'error': '删除失败，请重试'}), 500

@app.route('/api/categories')
@login_required
def get_categories():
    user = User.query.get(session['user_id'])
    ledger_id = user.ledger_id
    
    expense_categories = Category.query.filter_by(
        type='expense',
        ledger_id=ledger_id
    ).all()
    income_categories = Category.query.filter_by(
        type='income',
        ledger_id=ledger_id
    ).all()
    
    return jsonify({
        'expense': [{'id': c.id, 'name': c.name, 'icon': c.icon} for c in expense_categories],
        'income': [{'id': c.id, 'name': c.name, 'icon': c.icon} for c in income_categories]
    })

@app.route('/api/categories', methods=['POST'])
@login_required
def add_category():
    user = User.query.get(session['user_id'])
    data = request.get_json()
    
    try:
        name = data.get('name', '').strip()
        type_ = data.get('type')
        icon = data.get('icon', '📁')
        
        if not name or type_ not in ['expense', 'income']:
            return jsonify({'error': '参数无效'}), 400
        
        existing = Category.query.filter_by(
            name=name,
            type=type_,
            ledger_id=user.ledger_id
        ).first()
        
        if existing:
            return jsonify({'error': '分类已存在'}), 400
        
        category = Category(
            name=name,
            type=type_,
            icon=icon,
            is_default=False,
            ledger_id=user.ledger_id
        )
        db.session.add(category)
        db.session.commit()
        
        return jsonify({
            'success': True,
            'category': {'id': category.id, 'name': category.name, 'icon': category.icon}
        })
        
    except SQLAlchemyError as e:
        db.session.rollback()
        return jsonify({'error': '添加失败，请重试'}), 500

@app.route('/api/categories/<int:category_id>', methods=['PUT'])
@login_required
def update_category(category_id):
    user = User.query.get(session['user_id'])
    data = request.get_json()
    
    try:
        category = Category.query.filter_by(
            id=category_id,
            ledger_id=user.ledger_id
        ).first()
        
        if not category:
            return jsonify({'error': '分类不存在'}), 404
        
        name = data.get('name', '').strip()
        icon = data.get('icon')
        
        if name:
            category.name = name
        if icon:
            category.icon = icon
        
        db.session.commit()
        
        return jsonify({
            'success': True,
            'category': {'id': category.id, 'name': category.name, 'icon': category.icon}
        })
        
    except SQLAlchemyError as e:
        db.session.rollback()
        return jsonify({'error': '更新失败，请重试'}), 500

@app.route('/api/categories/<int:category_id>', methods=['DELETE'])
@login_required
def delete_category(category_id):
    user = User.query.get(session['user_id'])
    
    try:
        category = Category.query.filter_by(
            id=category_id,
            ledger_id=user.ledger_id
        ).first()
        
        if not category:
            return jsonify({'error': '分类不存在'}), 404
        
        if category.records or category.recurring_bills:
            return jsonify({'error': '该分类下有记录或周期账单，无法删除'}), 400
        
        db.session.delete(category)
        db.session.commit()
        
        return jsonify({'success': True})
        
    except SQLAlchemyError as e:
        db.session.rollback()
        return jsonify({'error': '删除失败，请重试'}), 500

@app.route('/api/budget', methods=['GET'])
@login_required
def get_budget():
    user = User.query.get(session['user_id'])
    ledger_id = user.ledger_id
    
    month = request.args.get('month')
    if month:
        year, m = map(int, month.split('-'))
    else:
        now = datetime.now()
        year = now.year
        m = now.month
    
    budget = Budget.query.filter_by(
        ledger_id=ledger_id,
        year=year,
        month=m
    ).first()
    
    start_date = datetime(year, m, 1)
    if m == 12:
        end_date = datetime(year + 1, 1, 1)
    else:
        end_date = datetime(year, m + 1, 1)
    
    records = Record.query.filter(
        Record.ledger_id == ledger_id,
        Record.type == 'expense',
        Record.created_at >= start_date,
        Record.created_at < end_date
    ).all()
    
    total_expense = sum(r.amount for r in records)
    
    budget_amount = budget.amount if budget else 0
    percentage = (total_expense / budget_amount * 100) if budget_amount > 0 else 0
    
    status = 'normal'
    if budget_amount > 0:
        if percentage >= 100:
            status = 'danger'
        elif percentage >= 80:
            status = 'warning'
    
    return jsonify({
        'budget': budget_amount,
        'spent': total_expense,
        'remaining': max(budget_amount - total_expense, 0),
        'percentage': round(percentage, 1),
        'status': status,
        'year': year,
        'month': m
    })

@app.route('/api/budget', methods=['POST'])
@login_required
def set_budget():
    user = User.query.get(session['user_id'])
    data = request.get_json()
    
    try:
        amount = float(data.get('amount', 0))
        year = data.get('year', datetime.now().year)
        month = data.get('month', datetime.now().month)
        
        if amount < 0:
            return jsonify({'error': '预算金额不能为负数'}), 400
        
        existing = Budget.query.filter_by(
            ledger_id=user.ledger_id,
            year=year,
            month=month
        ).first()
        
        if existing:
            existing.amount = amount
            existing.updated_at = datetime.utcnow()
        else:
            budget = Budget(
                amount=amount,
                year=year,
                month=month,
                ledger_id=user.ledger_id
            )
            db.session.add(budget)
        
        db.session.commit()
        
        return jsonify({'success': True})
        
    except SQLAlchemyError as e:
        db.session.rollback()
        return jsonify({'error': '设置失败，请重试'}), 500

@app.route('/api/recurring-bills', methods=['GET'])
@login_required
def get_recurring_bills():
    user = User.query.get(session['user_id'])
    ledger_id = user.ledger_id
    
    bills = RecurringBill.query.filter_by(ledger_id=ledger_id).order_by(RecurringBill.is_active.desc(), RecurringBill.created_at.desc()).all()
    
    result = []
    for bill in bills:
        result.append({
            'id': bill.id,
            'name': bill.name,
            'amount': bill.amount,
            'category_id': bill.category_id,
            'category_name': bill.category.name,
            'category_icon': bill.category.icon,
            'day_of_month': bill.day_of_month,
            'start_date': bill.start_date.strftime('%Y-%m-%d') if bill.start_date else None,
            'end_date': bill.end_date.strftime('%Y-%m-%d') if bill.end_date else None,
            'is_active': bill.is_active,
            'note': bill.note
        })
    
    return jsonify(result)

@app.route('/api/recurring-bills', methods=['POST'])
@login_required
def add_recurring_bill():
    user = User.query.get(session['user_id'])
    data = request.get_json()
    
    try:
        name = data.get('name', '').strip()
        amount = float(data.get('amount', 0))
        category_id = data.get('category_id')
        day_of_month = int(data.get('day_of_month', 1))
        start_date_str = data.get('start_date')
        end_date_str = data.get('end_date')
        note = data.get('note', '')
        
        if not name or amount <= 0 or not category_id:
            return jsonify({'error': '请填写完整信息'}), 400
        
        if day_of_month < 1 or day_of_month > 31:
            return jsonify({'error': '日期必须在1-31之间'}), 400
        
        category = Category.query.filter_by(
            id=category_id,
            ledger_id=user.ledger_id
        ).first()
        
        if not category:
            return jsonify({'error': '无效的分类'}), 400
        
        start_date = datetime.strptime(start_date_str, '%Y-%m-%d') if start_date_str else datetime.now()
        end_date = datetime.strptime(end_date_str, '%Y-%m-%d') if end_date_str else None
        
        bill = RecurringBill(
            name=name,
            amount=amount,
            category_id=category_id,
            day_of_month=day_of_month,
            start_date=start_date,
            end_date=end_date,
            note=note,
            ledger_id=user.ledger_id,
            created_by=user.id
        )
        db.session.add(bill)
        db.session.commit()
        
        return jsonify({'success': True, 'id': bill.id})
        
    except SQLAlchemyError as e:
        db.session.rollback()
        return jsonify({'error': '添加失败，请重试'}), 500
    except ValueError as e:
        return jsonify({'error': '日期格式错误'}), 400

@app.route('/api/recurring-bills/<int:bill_id>', methods=['PUT'])
@login_required
def update_recurring_bill(bill_id):
    user = User.query.get(session['user_id'])
    data = request.get_json()
    
    try:
        bill = RecurringBill.query.filter_by(
            id=bill_id,
            ledger_id=user.ledger_id
        ).first()
        
        if not bill:
            return jsonify({'error': '账单不存在'}), 404
        
        name = data.get('name', '').strip()
        if name:
            bill.name = name
        
        amount = data.get('amount')
        if amount is not None and float(amount) > 0:
            bill.amount = float(amount)
        
        category_id = data.get('category_id')
        if category_id:
            category = Category.query.filter_by(
                id=category_id,
                ledger_id=user.ledger_id
            ).first()
            if category:
                bill.category_id = category_id
        
        day_of_month = data.get('day_of_month')
        if day_of_month and 1 <= int(day_of_month) <= 31:
            bill.day_of_month = int(day_of_month)
        
        start_date_str = data.get('start_date')
        if start_date_str:
            bill.start_date = datetime.strptime(start_date_str, '%Y-%m-%d')
        
        end_date_str = data.get('end_date')
        if end_date_str:
            bill.end_date = datetime.strptime(end_date_str, '%Y-%m-%d')
        elif data.get('end_date') == '' or data.get('end_date') is None:
            bill.end_date = None
        
        is_active = data.get('is_active')
        if is_active is not None:
            bill.is_active = is_active
        
        note = data.get('note')
        if note is not None:
            bill.note = note
        
        db.session.commit()
        
        return jsonify({'success': True})
        
    except SQLAlchemyError as e:
        db.session.rollback()
        return jsonify({'error': '更新失败，请重试'}), 500
    except ValueError as e:
        return jsonify({'error': '日期格式错误'}), 400

@app.route('/api/recurring-bills/<int:bill_id>', methods=['DELETE'])
@login_required
def delete_recurring_bill(bill_id):
    user = User.query.get(session['user_id'])
    
    try:
        bill = RecurringBill.query.filter_by(
            id=bill_id,
            ledger_id=user.ledger_id
        ).first()
        
        if not bill:
            return jsonify({'error': '账单不存在'}), 404
        
        if bill.records:
            bill.is_active = False
            db.session.commit()
            return jsonify({'success': True, 'message': '账单已停用（已有记录无法删除）'})
        
        db.session.delete(bill)
        db.session.commit()
        
        return jsonify({'success': True})
        
    except SQLAlchemyError as e:
        db.session.rollback()
        return jsonify({'error': '删除失败，请重试'}), 500

@app.route('/api/export/excel')
@login_required
def export_excel():
    user = User.query.get(session['user_id'])
    ledger_id = user.ledger_id
    
    year = request.args.get('year', datetime.now().year, type=int)
    
    start_date = datetime(year, 1, 1)
    end_date = datetime(year + 1, 1, 1)
    
    records = Record.query.filter(
        Record.ledger_id == ledger_id,
        Record.created_at >= start_date,
        Record.created_at < end_date
    ).order_by(Record.created_at.asc()).all()
    
    wb = Workbook()
    
    ws_data = wb.active
    ws_data.title = '收支明细'
    
    headers = ['日期', '类型', '分类', '金额', '备注', '记录人']
    ws_data.append(headers)
    
    header_font = Font(bold=True, color='FFFFFF')
    header_fill = PatternFill(start_color='667eea', end_color='667eea', fill_type='solid')
    header_alignment = Alignment(horizontal='center')
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    
    for col_num, header in enumerate(headers, 1):
        cell = ws_data.cell(row=1, column=col_num)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
        cell.border = thin_border
    
    total_income = 0
    total_expense = 0
    
    for row_num, record in enumerate(records, 2):
        type_name = '收入' if record.type == 'income' else '支出'
        if record.type == 'income':
            total_income += record.amount
        else:
            total_expense += record.amount
        
        row_data = [
            record.created_at.strftime('%Y-%m-%d %H:%M'),
            type_name,
            record.category.name,
            record.amount,
            record.note or '',
            record.user.username
        ]
        ws_data.append(row_data)
        
        for col_num in range(1, 7):
            cell = ws_data.cell(row=row_num, column=col_num)
            cell.border = thin_border
    
    ws_data.column_dimensions['A'].width = 20
    ws_data.column_dimensions['B'].width = 10
    ws_data.column_dimensions['C'].width = 12
    ws_data.column_dimensions['D'].width = 12
    ws_data.column_dimensions['E'].width = 25
    ws_data.column_dimensions['F'].width = 12
    
    ws_stats = wb.create_sheet('年度统计')
    
    stats_headers = ['项目', '金额']
    ws_stats.append(stats_headers)
    
    for col_num, header in enumerate(stats_headers, 1):
        cell = ws_stats.cell(row=1, column=col_num)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
        cell.border = thin_border
    
    stats_data = [
        ('年度总收入', total_income),
        ('年度总支出', total_expense),
        ('年度结余', total_income - total_expense)
    ]
    
    for row_num, (item, amount) in enumerate(stats_data, 2):
        ws_stats.append([item, amount])
        for col_num in range(1, 3):
            cell = ws_stats.cell(row=row_num, column=col_num)
            cell.border = thin_border
    
    ws_stats.column_dimensions['A'].width = 15
    ws_stats.column_dimensions['B'].width = 15
    
    excel_data = BytesIO()
    wb.save(excel_data)
    excel_data.seek(0)
    
    response = make_response(excel_data.getvalue())
    response.headers['Content-Type'] = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    response.headers['Content-Disposition'] = f'attachment; filename=家庭账本_{year}年.xlsx'
    
    return response

@app.route('/api/stats/monthly')
@login_required
def get_monthly_stats():
    user = User.query.get(session['user_id'])
    ledger_id = user.ledger_id
    ledger = user.ledger
    
    month = request.args.get('month')
    if month:
        year, m = map(int, month.split('-'))
        start_date = datetime(year, m, 1)
        if m == 12:
            end_date = datetime(year + 1, 1, 1)
        else:
            end_date = datetime(year, m + 1, 1)
    else:
        now = datetime.now()
        start_date = datetime(now.year, now.month, 1)
        if now.month == 12:
            end_date = datetime(now.year + 1, 1, 1)
        else:
            end_date = datetime(now.year, now.month + 1, 1)
    
    records = Record.query.filter(
        Record.ledger_id == ledger_id,
        Record.created_at >= start_date,
        Record.created_at < end_date
    ).all()
    
    user_expense = {}
    for u in ledger.users:
        user_expense[u.username] = 0
    
    total_expense = 0
    total_income = 0
    category_expense = {}
    
    for r in records:
        if r.type == 'expense':
            total_expense += r.amount
            user_expense[r.user.username] += r.amount
            if r.category.name not in category_expense:
                category_expense[r.category.name] = 0
            category_expense[r.category.name] += r.amount
        else:
            total_income += r.amount
    
    pie_data = []
    for cat, amount in category_expense.items():
        pie_data.append({
            'name': cat,
            'value': amount
        })
    
    return jsonify({
        'total_expense': total_expense,
        'total_income': total_income,
        'user_expense': user_expense,
        'pie_data': pie_data,
        'has_expense': len(pie_data) > 0
    })

@app.route('/api/stats/trend')
@login_required
def get_trend_stats():
    user = User.query.get(session['user_id'])
    ledger_id = user.ledger_id
    
    today = datetime.now()
    data = []
    
    for i in range(5, -1, -1):
        if today.month - i <= 0:
            year = today.year - 1
            month = today.month - i + 12
        else:
            year = today.year
            month = today.month - i
        
        start_date = datetime(year, month, 1)
        if month == 12:
            end_date = datetime(year + 1, 1, 1)
        else:
            end_date = datetime(year, month + 1, 1)
        
        records = Record.query.filter(
            Record.ledger_id == ledger_id,
            Record.created_at >= start_date,
            Record.created_at < end_date
        ).all()
        
        expense = sum(r.amount for r in records if r.type == 'expense')
        income = sum(r.amount for r in records if r.type == 'income')
        
        data.append({
            'month': f'{year}年{month}月',
            'expense': expense,
            'income': income
        })
    
    return jsonify(data)

@app.route('/api/invite-code')
@login_required
def get_invite_code():
    user = User.query.get(session['user_id'])
    return jsonify({'invite_code': user.ledger.invite_code})

def migrate_existing_data():
    with app.app_context():
        default_cats = Category.query.filter_by(is_default=True, ledger_id=None).all()
        if not default_cats:
            return
        
        ledgers = Ledger.query.all()
        for ledger in ledgers:
            has_cats = Category.query.filter_by(ledger_id=ledger.id).first()
            if not has_cats:
                for cat in default_cats:
                    new_cat = Category(
                        name=cat.name,
                        type=cat.type,
                        icon=cat.icon,
                        is_default=False,
                        ledger_id=ledger.id
                    )
                    db.session.add(new_cat)
        db.session.commit()

if __name__ == '__main__':
    with app.app_context():
        db.create_all()
        init_global_categories()
        migrate_existing_data()
        process_recurring_bills()
    app.run(debug=True, host='0.0.0.0', port=5000)
