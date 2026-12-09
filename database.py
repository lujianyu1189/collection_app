"""
收款管理系统 - 数据库模块
使用SQLite存储客户档案、收款记录、回款记录
"""
import sqlite3
import os
from datetime import datetime
from kivy.app import App  # 确保文件顶部导入了 App

class Database:
    def __init__(self, db_path=None):
        if db_path is None:
            try:
                app = App.get_running_app()
                if app:
                    # 安卓下的专属路径，确保有读写权限
                    db_path = os.path.join(app.user_data_dir, 'collection.db')
                else:
                    db_path = 'collection.db'
            except:
                db_path = 'collection.db'
        self.db_path = db_path
        self.init_database()

    
    def get_connection(self):
        conn = sqlite3.connect(self.db_path)
        conn.row_factory = sqlite3.Row
        return conn
    
    def init_database(self):
        """初始化数据库表"""
        conn = self.get_connection()
        cursor = conn.cursor()
        
        # 客户档案表
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS customers (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL,
                contact_person TEXT DEFAULT '',
                phone TEXT DEFAULT '',
                address TEXT DEFAULT '',
                bank_account TEXT DEFAULT '',
                notes TEXT DEFAULT '',
                created_at TEXT DEFAULT (datetime('now', 'localtime')),
                updated_at TEXT DEFAULT (datetime('now', 'localtime'))
            )
        ''')
        
        # 收款记录表（应收账款 - 应该收的钱）
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS receivables (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                customer_id INTEGER NOT NULL,
                amount REAL NOT NULL,
                description TEXT DEFAULT '',
                invoice_no TEXT DEFAULT '',
                due_date TEXT DEFAULT '',
                status TEXT DEFAULT 'pending',
                created_at TEXT DEFAULT (datetime('now', 'localtime')),
                FOREIGN KEY (customer_id) REFERENCES customers(id)
            )
        ''')
        
        # 回款记录表（实际收到的钱）
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS payments (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                customer_id INTEGER NOT NULL,
                receivable_id INTEGER,
                amount REAL NOT NULL,
                payment_date TEXT DEFAULT (date('now', 'localtime')),
                payment_method TEXT DEFAULT '银行转账',
                receipt_no TEXT DEFAULT '',
                notes TEXT DEFAULT '',
                created_at TEXT DEFAULT (datetime('now', 'localtime')),
                FOREIGN KEY (customer_id) REFERENCES customers(id),
                FOREIGN KEY (receivable_id) REFERENCES receivables(id)
            )
        ''')
        
        conn.commit()
        conn.close()
    
    # ========== 客户管理 ==========
    def add_customer(self, name, contact_person='', phone='', address='', bank_account='', notes=''):
        conn = self.get_connection()
        cursor = conn.cursor()
        cursor.execute(
            'INSERT INTO customers (name, contact_person, phone, address, bank_account, notes) VALUES (?, ?, ?, ?, ?, ?)',
            (name, contact_person, phone, address, bank_account, notes)
        )
        conn.commit()
        cid = cursor.lastrowid
        conn.close()
        return cid
    
    def update_customer(self, customer_id, name, contact_person='', phone='', address='', bank_account='', notes=''):
        conn = self.get_connection()
        cursor = conn.cursor()
        cursor.execute(
            '''UPDATE customers SET name=?, contact_person=?, phone=?, address=?, 
               bank_account=?, notes=?, updated_at=datetime('now', 'localtime') WHERE id=?''',
            (name, contact_person, phone, address, bank_account, notes, customer_id)
        )
        conn.commit()
        conn.close()
    
    def delete_customer(self, customer_id):
        conn = self.get_connection()
        cursor = conn.cursor()
        cursor.execute('DELETE FROM payments WHERE customer_id=?', (customer_id,))
        cursor.execute('DELETE FROM receivables WHERE customer_id=?', (customer_id,))
        cursor.execute('DELETE FROM customers WHERE id=?', (customer_id,))
        conn.commit()
        conn.close()
    
    def get_all_customers(self):
        conn = self.get_connection()
        cursor = conn.cursor()
        cursor.execute('SELECT * FROM customers ORDER BY name')
        rows = [dict(r) for r in cursor.fetchall()]
        conn.close()
        return rows
    
    def get_customer(self, customer_id):
        conn = self.get_connection()
        cursor = conn.cursor()
        cursor.execute('SELECT * FROM customers WHERE id=?', (customer_id,))
        row = cursor.fetchone()
        conn.close()
        return dict(row) if row else None
    
    def search_customers(self, keyword):
        conn = self.get_connection()
        cursor = conn.cursor()
        cursor.execute(
            'SELECT * FROM customers WHERE name LIKE ? OR contact_person LIKE ? OR phone LIKE ? ORDER BY name',
            (f'%{keyword}%', f'%{keyword}%', f'%{keyword}%')
        )
        rows = [dict(r) for r in cursor.fetchall()]
        conn.close()
        return rows
    
    # ========== 收款记录（应收） ==========
    def add_receivable(self, customer_id, amount, description='', invoice_no='', due_date=''):
        conn = self.get_connection()
        cursor = conn.cursor()
        cursor.execute(
            'INSERT INTO receivables (customer_id, amount, description, invoice_no, due_date) VALUES (?, ?, ?, ?, ?)',
            (customer_id, amount, description, invoice_no, due_date)
        )
        conn.commit()
        rid = cursor.lastrowid
        conn.close()
        return rid
    
    def update_receivable(self, receivable_id, customer_id, amount, description='', invoice_no='', due_date=''):
        conn = self.get_connection()
        cursor = conn.cursor()
        cursor.execute(
            'UPDATE receivables SET customer_id=?, amount=?, description=?, invoice_no=?, due_date=? WHERE id=?',
            (customer_id, amount, description, invoice_no, due_date, receivable_id)
        )
        conn.commit()
        conn.close()
    
    def delete_receivable(self, receivable_id):
        conn = self.get_connection()
        cursor = conn.cursor()
        cursor.execute('DELETE FROM payments WHERE receivable_id=?', (receivable_id,))
        cursor.execute('DELETE FROM receivables WHERE id=?', (receivable_id,))
        conn.commit()
        conn.close()
    
    def get_receivables_by_customer(self, customer_id):
        conn = self.get_connection()
        cursor = conn.cursor()
        cursor.execute('SELECT * FROM receivables WHERE customer_id=? ORDER BY created_at DESC', (customer_id,))
        rows = [dict(r) for r in cursor.fetchall()]
        conn.close()
        return rows
    
    def get_all_receivables(self):
        conn = self.get_connection()
        cursor = conn.cursor()
        cursor.execute('''
            SELECT r.*, c.name as customer_name 
            FROM receivables r 
            JOIN customers c ON r.customer_id = c.id 
            ORDER BY r.created_at DESC
        ''')
        rows = [dict(r) for r in cursor.fetchall()]
        conn.close()
        return rows
    
    # ========== 回款记录 ==========
    def add_payment(self, customer_id, amount, payment_date=None, payment_method='银行转账', receipt_no='', notes='', receivable_id=None):
        conn = self.get_connection()
        cursor = conn.cursor()
        if payment_date is None:
            payment_date = datetime.now().strftime('%Y-%m-%d')
        cursor.execute(
            'INSERT INTO payments (customer_id, receivable_id, amount, payment_date, payment_method, receipt_no, notes) VALUES (?, ?, ?, ?, ?, ?, ?)',
            (customer_id, receivable_id, amount, payment_date, payment_method, receipt_no, notes)
        )
        conn.commit()
        pid = cursor.lastrowid
        conn.close()
        return pid
    
    def update_payment(self, payment_id, customer_id, amount, payment_date, payment_method='银行转账', receipt_no='', notes='', receivable_id=None):
        conn = self.get_connection()
        cursor = conn.cursor()
        cursor.execute(
            'UPDATE payments SET customer_id=?, receivable_id=?, amount=?, payment_date=?, payment_method=?, receipt_no=?, notes=? WHERE id=?',
            (customer_id, receivable_id, amount, payment_date, payment_method, receipt_no, notes, payment_id)
        )
        conn.commit()
        conn.close()
    
    def delete_payment(self, payment_id):
        conn = self.get_connection()
        cursor = conn.cursor()
        cursor.execute('DELETE FROM payments WHERE id=?', (payment_id,))
        conn.commit()
        conn.close()
    
    def get_payments_by_customer(self, customer_id):
        conn = self.get_connection()
        cursor = conn.cursor()
        cursor.execute('SELECT * FROM payments WHERE customer_id=? ORDER BY payment_date DESC', (customer_id,))
        rows = [dict(r) for r in cursor.fetchall()]
        conn.close()
        return rows
    
    def get_all_payments(self):
        conn = self.get_connection()
        cursor = conn.cursor()
        cursor.execute('''
            SELECT p.*, c.name as customer_name 
            FROM payments p 
            JOIN customers c ON p.customer_id = c.id 
            ORDER BY p.payment_date DESC
        ''')
        rows = [dict(r) for r in cursor.fetchall()]
        conn.close()
        return rows
    
    # ========== 统计与查询 ==========
    def get_customer_balance(self, customer_id):
        """获取客户应收余额（应收总额 - 已回款总额）"""
        conn = self.get_connection()
        cursor = conn.cursor()
        cursor.execute('SELECT COALESCE(SUM(amount), 0) FROM receivables WHERE customer_id=?', (customer_id,))
        total_receivable = cursor.fetchone()[0]
        cursor.execute('SELECT COALESCE(SUM(amount), 0) FROM payments WHERE customer_id=?', (customer_id,))
        total_payment = cursor.fetchone()[0]
        conn.close()
        return round(total_receivable - total_payment, 2)
    
    def get_customer_ledger(self, customer_id):
        """获取客户明细账（收款和回款按时间排序）"""
        conn = self.get_connection()
        cursor = conn.cursor()
        
        # 获取收款记录
        cursor.execute('''
            SELECT id, 'receivable' as type, amount, description as memo, 
                   COALESCE(due_date, created_at) as date, invoice_no as ref_no
            FROM receivables WHERE customer_id=?
        ''', (customer_id,))
        receivables = [dict(r) for r in cursor.fetchall()]
        
        # 获取回款记录
        cursor.execute('''
            SELECT id, 'payment' as type, amount, notes as memo, 
                   payment_date as date, receipt_no as ref_no
            FROM payments WHERE customer_id=?
        ''', (customer_id,))
        payments = [dict(r) for r in cursor.fetchall()]
        
        conn.close()
        
        # 合并并按日期排序
        ledger = receivables + payments
        ledger.sort(key=lambda x: x['date'])
        
        # 计算累计余额
        balance = 0
        for item in ledger:
            if item['type'] == 'receivable':
                balance += item['amount']
            else:
                balance -= item['amount']
            item['balance'] = round(balance, 2)
        
        return ledger
    
    def get_overdue_summary(self):
        """获取应收账款概览（哪些客户有多少款未收回）"""
        conn = self.get_connection()
        cursor = conn.cursor()
        
        cursor.execute('''
            SELECT c.id, c.name, c.phone,
                   COALESCE((SELECT SUM(amount) FROM receivables WHERE customer_id=c.id), 0) as total_receivable,
                   COALESCE((SELECT SUM(amount) FROM payments WHERE customer_id=c.id), 0) as total_payment
            FROM customers c
            ORDER BY c.name
        ''')
        
        results = []
        total_overdue = 0
        for row in cursor.fetchall():
            row = dict(row)
            balance = round(row['total_receivable'] - row['total_payment'], 2)
            if balance > 0:
                total_overdue += balance
                results.append({
                    'customer_id': row['id'],
                    'customer_name': row['name'],
                    'phone': row['phone'],
                    'total_receivable': round(row['total_receivable'], 2),
                    'total_payment': round(row['total_payment'], 2),
                    'balance': balance
                })
        
        conn.close()
        return {'customers': results, 'total_overdue': round(total_overdue, 2)}
    
    def get_dashboard_stats(self):
        """获取仪表盘统计数据"""
        conn = self.get_connection()
        cursor = conn.cursor()
        
        cursor.execute('SELECT COUNT(*) FROM customers')
        customer_count = cursor.fetchone()[0]
        
        cursor.execute('SELECT COALESCE(SUM(amount), 0) FROM receivables')
        total_receivable = cursor.fetchone()[0]
        
        cursor.execute('SELECT COALESCE(SUM(amount), 0) FROM payments')
        total_payment = cursor.fetchone()[0]
        
        balance = round(total_receivable - total_payment, 2)
        
        # 本月回款
        cursor.execute('''
            SELECT COALESCE(SUM(amount), 0) FROM payments 
            WHERE strftime('%Y-%m', payment_date) = strftime('%Y-%m', 'now', 'localtime')
        ''')
        month_payment = cursor.fetchone()[0]
        
        conn.close()
        return {
            'customer_count': customer_count,
            'total_receivable': round(total_receivable, 2),
            'total_payment': round(total_payment, 2),
            'balance': balance,
            'month_payment': round(month_payment, 2)
        }
