"""
收款管理系统 - 安卓APP主程序 (数据刷新强化版)
"""
import os
import sys
import calendar
from datetime import datetime

from kivy.app import App
from kivy.uix.boxlayout import BoxLayout
from kivy.uix.screenmanager import ScreenManager, Screen
from kivy.uix.scrollview import ScrollView
from kivy.uix.gridlayout import GridLayout
from kivy.uix.label import Label
from kivy.uix.textinput import TextInput
from kivy.uix.button import Button
from kivy.uix.popup import Popup
from kivy.uix.spinner import Spinner, SpinnerOption
from kivy.properties import StringProperty, NumericProperty, ListProperty
from kivy.metrics import dp, sp
from kivy.graphics import Color, Rectangle, RoundedRectangle, Line
from kivy.core.window import Window
from kivy.utils import platform
from kivy.core.text import LabelBase

from database import Database
from excel_export import export_customer_ledger, export_overdue_summary, export_all_records, HAS_OPENPYXL

# ==================== 字体与全局样式设置 ====================
def register_chinese_font():
    font_paths = []
    if platform == 'win':
        font_paths = ['C:/Windows/Fonts/msyh.ttc']
    elif platform == 'darwin':
        font_paths = ['/System/Library/Fonts/PingFang.ttc']
    else:
        # Android 下直接读取根目录的字体文件
        font_paths = ['msyh.ttf'] 
        
    for path in font_paths:
        if os.path.exists(path):
            LabelBase.register(name='Roboto', fn_regular=path)
            LabelBase.register(name='Roboto-Bold', fn_regular=path)
            return

register_chinese_font()

Window.clearcolor = (0.97, 0.98, 0.99, 1)
if platform not in ('android', 'ios'):
    Window.size = (400, 750)

COLOR_PRIMARY = [0.39, 0.40, 0.95, 1]    # 靛蓝
COLOR_SUCCESS = [0.06, 0.72, 0.51, 1]    # 翡翠绿
COLOR_WARNING = [0.96, 0.62, 0.04, 1]    # 琥珀
COLOR_DANGER  = [0.96, 0.25, 0.37, 1]    # 玫瑰红
COLOR_GRAY    = [0.8, 0.8, 0.8, 1]       # 灰色按钮
COLOR_TEXT    = [0.1, 0.1, 0.1, 1]       # 主文本色
COLOR_TEXT_SUB= [0.5, 0.5, 0.5, 1]       # 辅助文本色

# ==================== 现代化 UI 组件库 ====================

class ModernButton(Button):
    def __init__(self, bg_color=COLOR_PRIMARY, text_color=(1, 1, 1, 1), **kwargs):
        super().__init__(**kwargs)
        self.background_normal = ''
        self.background_down = ''
        self.background_color = (0, 0, 0, 0)
        self.font_size = sp(14)
        self.bold = True
        self.color = text_color
        self.bg_color = bg_color
        
        with self.canvas.before:
            self._bg_color = Color(*bg_color)
            self._bg_rect = RoundedRectangle(radius=[dp(8)], pos=self.pos, size=self.size)
        
        self.bind(pos=self._update_rect, size=self._update_rect, state=self._update_state)
    
    def _update_rect(self, *args):
        self._bg_rect.pos = self.pos
        self._bg_rect.size = self.size
        
    def _update_state(self, *args):
        if self.state == 'down':
            self._bg_color.rgba = [c * 0.8 for c in self.bg_color[:3]] + [1]
        else:
            self._bg_color.rgba = self.bg_color


class ModernTextInput(TextInput):
    def __init__(self, **kwargs):
        super().__init__(**kwargs)
        self.background_normal = ''
        self.background_active = ''
        self.background_color = (1, 1, 1, 1) 
        self.foreground_color = (0, 0, 0, 1)
        self.disabled_foreground_color = (0, 0, 0, 1) 
        self.hint_text_color = (0.7, 0.7, 0.7, 1) 
        self.cursor_color = COLOR_PRIMARY
        self.font_size = sp(14)
        self.padding = [dp(12), dp(12), dp(12), dp(12)]
        
        with self.canvas.before:
            self._border_color = Color(0.85, 0.85, 0.85, 1)
            self._border_line = Line(rounded_rectangle=(self.x, self.y, self.width, self.height, dp(6)), width=1)
            
        self.bind(pos=self._update_rect, size=self._update_rect, focus=self._update_border)
    
    def _update_rect(self, *args):
        self._border_line.rounded_rectangle = (self.x, self.y, self.width, self.height, dp(6))
        
    def _update_border(self, instance, value):
        if value: 
            self._border_color.rgba = COLOR_PRIMARY  
        else:
            self._border_color.rgba = (0.85, 0.85, 0.85, 1)


class ModernSpinnerOption(SpinnerOption):
    def __init__(self, **kwargs):
        super().__init__(**kwargs)
        self.background_normal = ''
        self.background_down = ''
        self.background_color = (0, 0, 0, 0)
        self.color = (0.1, 0.1, 0.1, 1)
        self.font_size = sp(14)
        self.height = dp(44)
        with self.canvas.before:
            self._bg_color = Color(1, 1, 1, 1)
            self._bg_rect = Rectangle(pos=self.pos, size=self.size)
        self.bind(pos=self._update_rect, size=self._update_rect, state=self._update_state)
        
    def _update_rect(self, *args):
        self._bg_rect.pos = self.pos
        self._bg_rect.size = self.size
    def _update_state(self, *args):
        if self.state == 'down': self._bg_color.rgba = (0.9, 0.9, 0.9, 1)
        else: self._bg_color.rgba = (1, 1, 1, 1)


class ModernSpinner(Spinner):
    def __init__(self, **kwargs):
        super().__init__(**kwargs)
        self.background_normal = ''
        self.background_down = ''
        self.background_color = (0, 0, 0, 0)
        self.color = (0.1, 0.1, 0.1, 1)
        self.font_size = sp(14)
        self.option_cls = ModernSpinnerOption
        
        with self.canvas.before:
            self._bg_color = Color(1, 1, 1, 1)
            self._bg_rect = RoundedRectangle(radius=[dp(6)], pos=self.pos, size=self.size)
            self._border_color = Color(0.85, 0.85, 0.85, 1)
            self._border_line = Line(rounded_rectangle=(self.x, self.y, self.width, self.height, dp(6)), width=1)
        self.bind(pos=self._update_rect, size=self._update_rect)
    def _update_rect(self, *args):
        self._bg_rect.pos = self.pos
        self._bg_rect.size = self.size
        self._border_line.rounded_rectangle = (self.x, self.y, self.width, self.height, dp(6))


class ModernPopup(Popup):
    def __init__(self, **kwargs):
        super().__init__(**kwargs)
        self.background = ''
        self.background_color = (1, 1, 1, 1) 
        self.title_color = COLOR_TEXT
        self.separator_color = (0.9, 0.9, 0.9, 1)
        self.title_size = sp(18)
        self.title_align = 'center'


class CalendarPopup(ModernPopup):
    def __init__(self, callback, initial_date_str=None, **kwargs):
        super().__init__(title='选择日期', size_hint=(0.85, 0.75), **kwargs)
        self.callback = callback
        
        if initial_date_str:
            try:
                self.current_date = datetime.strptime(initial_date_str, '%Y-%m-%d').date()
            except:
                self.current_date = datetime.now().date()
        else:
            self.current_date = datetime.now().date()
            
        self.year = self.current_date.year
        self.month = self.current_date.month
        
        self.layout = BoxLayout(orientation='vertical', spacing=dp(10), padding=dp(10))
        self.add_widget(self.layout)
        
        self.header = BoxLayout(size_hint_y=None, height=dp(44), spacing=dp(10))
        self.prev_btn = ModernButton(text='<', bg_color=COLOR_GRAY, text_color=COLOR_TEXT, size_hint_x=None, width=dp(44))
        self.prev_btn.bind(on_press=self.prev_month)
        self.next_btn = ModernButton(text='>', bg_color=COLOR_GRAY, text_color=COLOR_TEXT, size_hint_x=None, width=dp(44))
        self.next_btn.bind(on_press=self.next_month)
        self.title_label = Label(text='', font_size=sp(16), bold=True, color=COLOR_TEXT)
        self.header.add_widget(self.prev_btn)
        self.header.add_widget(self.title_label)
        self.header.add_widget(self.next_btn)
        self.layout.add_widget(self.header)
        
        self.week_header = GridLayout(cols=7, size_hint_y=None, height=dp(30))
        for day in ['一', '二', '三', '四', '五', '六', '日']:
            lbl = Label(text=day, font_size=sp(12), color=COLOR_TEXT_SUB)
            self.week_header.add_widget(lbl)
        self.layout.add_widget(self.week_header)
        
        self.grid = GridLayout(cols=7, spacing=dp(2))
        self.layout.add_widget(self.grid)
        
        self.update_calendar()
        
    def update_calendar(self):
        self.title_label.text = f"{self.year}年 {self.month}月"
        self.grid.clear_widgets()
        
        first_weekday, days_in_month = calendar.monthrange(self.year, self.month)
        
        for _ in range(first_weekday):
            self.grid.add_widget(Label())
            
        for day in range(1, days_in_month + 1):
            date_str = f"{self.year}-{self.month:02d}-{day:02d}"
            is_selected = (self.year == self.current_date.year and 
                           self.month == self.current_date.month and 
                           day == self.current_date.day)
                           
            btn_color = COLOR_PRIMARY if is_selected else (1, 1, 1, 1)
            text_color = (1, 1, 1, 1) if is_selected else COLOR_TEXT
            
            btn = ModernButton(text=str(day), bg_color=btn_color, text_color=text_color)
            btn.bind(on_press=lambda x, d=date_str: self.select_date(d))
            self.grid.add_widget(btn)
            
    def prev_month(self, *args):
        if self.month == 1:
            self.year -= 1
            self.month = 12
        else:
            self.month -= 1
        self.update_calendar()
        
    def next_month(self, *args):
        if self.month == 12:
            self.year += 1
            self.month = 1
        else:
            self.month += 1
        self.update_calendar()
        
    def select_date(self, date_str):
        self.callback(date_str)
        self.dismiss()


class StatCard(BoxLayout):
    title = StringProperty('')
    value = StringProperty('0')
    color = ListProperty(COLOR_PRIMARY) 
    
    def __init__(self, **kwargs):
        super().__init__(**kwargs)
        self.orientation = 'vertical'
        self.padding = dp(16)
        self.size_hint_y = None
        self.height = dp(90)
        
        with self.canvas.before:
            self._bg_color = Color(*self.color)
            self._bg_rect = RoundedRectangle(radius=[dp(16)], pos=self.pos, size=self.size)
        self.bind(pos=self._update_bg, size=self._update_bg, color=self._update_color)
        
        self._title_label = Label(text=self.title, font_size=sp(13), color=(1, 1, 1, 0.85),
                                   size_hint_y=0.4, halign='left', valign='bottom')
        self._title_label.bind(texture_size=self._title_label.setter('text_size'))
        
        self._value_label = Label(text=self.value, font_size=sp(24), bold=True, color=(1, 1, 1, 1),
                                   size_hint_y=0.6, halign='left', valign='top')
        self._value_label.bind(texture_size=self._value_label.setter('text_size'))
        
        self.add_widget(self._title_label)
        self.add_widget(self._value_label)
        self.bind(value=self._update_value)
    
    def _update_bg(self, *args):
        self._bg_rect.pos = self.pos
        self._bg_rect.size = self.size
    
    def _update_color(self, *args):
        self._bg_color.rgba = self.color

    def _update_value(self, instance, val):
        if hasattr(self, '_value_label'):
            self._value_label.text = val


class CustomerItem(BoxLayout):
    customer_id = NumericProperty(0)
    customer_name = StringProperty('')
    phone = StringProperty('')
    balance = StringProperty('0.00')
    
    def __init__(self, **kwargs):
        super().__init__(**kwargs)
        self.orientation = 'horizontal'
        self.size_hint_y = None
        self.height = dp(72)
        self.padding = [dp(16), dp(10)]
        self.spacing = dp(12)
        
        with self.canvas.before:
            Color(1, 1, 1, 1)
            self._bg = RoundedRectangle(radius=[dp(12)], pos=self.pos, size=self.size)
        self.bind(pos=self._update_bg, size=self._update_bg)
        
        info_layout = BoxLayout(orientation='vertical', size_hint_x=0.65, spacing=dp(4))
        self._name_label = Label(text=self.customer_name, font_size=sp(16), bold=True,
                                  color=COLOR_TEXT, halign='left', valign='middle')
        self._name_label.bind(texture_size=self._name_label.setter('text_size'))
        self._phone_label = Label(text=self.phone, font_size=sp(12), color=COLOR_TEXT_SUB,
                                   halign='left', valign='middle')
        self._phone_label.bind(texture_size=self._phone_label.setter('text_size'))
        info_layout.add_widget(self._name_label)
        info_layout.add_widget(self._phone_label)
        
        balance_layout = BoxLayout(orientation='vertical', size_hint_x=0.35)
        self._balance_label = Label(text='', font_size=sp(16), bold=True, halign='right', valign='middle')
        self._balance_label.bind(texture_size=self._balance_label.setter('text_size'))
        balance_layout.add_widget(self._balance_label)
        
        self.add_widget(info_layout)
        self.add_widget(balance_layout)
        self._update_balance_display()
    
    def _update_bg(self, *args):
        self._bg.pos = self.pos
        self._bg.size = self.size
    
    def _update_balance_display(self):
        try:
            bal = float(self.balance)
            if bal > 0:
                self._balance_label.text = f"¥{bal:,.2f}\n[未回款]"
                self._balance_label.color = COLOR_DANGER
            elif bal < 0:
                self._balance_label.text = f"¥{abs(bal):,.2f}\n[多回款]"
                self._balance_label.color = COLOR_SUCCESS
            else:
                self._balance_label.text = "已结清"
                self._balance_label.color = COLOR_TEXT_SUB
        except:
            self._balance_label.text = "¥0.00"
            self._balance_label.color = COLOR_TEXT_SUB


# ==================== 辅助方法 ====================
def show_msg_popup(title, text, is_error=False):
    content = BoxLayout(orientation='vertical', padding=dp(20), spacing=dp(10))
    lbl = Label(text=text, font_size=sp(14), 
                color=COLOR_DANGER if is_error else COLOR_TEXT, 
                halign='center', valign='middle')
    lbl.bind(width=lambda instance, value: setattr(instance, 'text_size', (value, None)))
    content.add_widget(lbl)
    popup = ModernPopup(title=title, content=content, size_hint=(0.85, 0.4))
    popup.open()

def get_export_dir():
    """获取安全的导出路径，避免安卓系统权限拒绝导致闪退"""
    if platform == 'android':
        return App.get_running_app().user_data_dir
    else:
        return get_export_dir()

# ==================== 界面屏幕 ====================

class DashboardScreen(Screen):
    def __init__(self, **kwargs):
        super().__init__(**kwargs)
        layout = BoxLayout(orientation='vertical', padding=dp(20), spacing=dp(16))
        
        title_bar = BoxLayout(size_hint_y=None, height=dp(50))
        title = Label(text='收款管理系统', font_size=sp(24), bold=True, color=COLOR_TEXT, halign='left')
        title.bind(texture_size=title.setter('text_size'))
        title_bar.add_widget(title)
        layout.add_widget(title_bar)
        
        self.stats_grid = GridLayout(cols=2, spacing=dp(12), size_hint_y=None, height=dp(300))
        self.stat_customers = StatCard(title='客户总数', value='0', color=COLOR_PRIMARY)
        self.stat_receivable = StatCard(title='应收总额', value='¥0', color=COLOR_WARNING)
        self.stat_payment = StatCard(title='已回款额', value='¥0', color=COLOR_SUCCESS)
        self.stat_balance = StatCard(title='未回款余额', value='¥0', color=COLOR_DANGER)
        self.stat_month = StatCard(title='本月回款', value='¥0', color=[0.55, 0.36, 0.96, 1])
        
        for card in [self.stat_customers, self.stat_receivable, self.stat_payment, self.stat_balance, self.stat_month]:
            self.stats_grid.add_widget(card)
        layout.add_widget(self.stats_grid)
        
        menu_label = Label(text='快捷功能', font_size=sp(18), bold=True, color=COLOR_TEXT, size_hint_y=None, height=dp(30), halign='left')
        menu_label.bind(texture_size=menu_label.setter('text_size'))
        layout.add_widget(menu_label)
        
        menu_grid = GridLayout(cols=3, spacing=dp(12), size_hint_y=None, height=dp(110))
        menus = [
            ('客户档案', 'customers'), ('收款登记', 'receivables'), ('回款登记', 'payments'),
            ('明细账查询', 'ledger'), ('应收概览', 'overdue'), ('导出 Excel', 'export'),
        ]
        for text, screen_name in menus:
            btn = ModernButton(text=text, bg_color=(0.10, 0.45, 0.20, 1), text_color=(1,1,1,1))
            btn.bind(on_press=lambda x, sn=screen_name: self.goto(sn))
            menu_grid.add_widget(btn)
            
        layout.add_widget(menu_grid)
        layout.add_widget(Label())
        self.add_widget(layout)
    
    def goto(self, screen_name):
        self.manager.transition.direction = 'left'
        self.manager.current = screen_name
    
    def refresh_stats(self):
        # 修复：直接从 App 获取 db 实例，避免因绑定问题导致 self.db 为 None
        app = App.get_running_app()
        if not app or not hasattr(app, 'db'):
            return
            
        try:
            stats = app.db.get_dashboard_stats()
            print(f"📊 [主页数据刷新] 客户数: {stats.get('customer_count')}, 未回款: {stats.get('balance')}")
            
            self.stat_customers.value = str(stats.get('customer_count', 0))
            self.stat_receivable.value = f"¥{stats.get('total_receivable', 0):,.2f}"
            self.stat_payment.value = f"¥{stats.get('total_payment', 0):,.2f}"
            self.stat_balance.value = f"¥{stats.get('balance', 0):,.2f}"
            self.stat_month.value = f"¥{stats.get('month_payment', 0):,.2f}"
        except Exception as e:
            print("❌ 刷新主页数据出错:", e)
    
    def on_enter(self):
        self.refresh_stats()


class CustomerListScreen(Screen):
    def __init__(self, **kwargs):
        super().__init__(**kwargs)
        self.main_layout = BoxLayout(orientation='vertical', padding=dp(16), spacing=dp(12))
        
        top_bar = BoxLayout(size_hint_y=None, height=dp(44), spacing=dp(8))
        back_btn = ModernButton(text='← 返回', bg_color=COLOR_GRAY, text_color=COLOR_TEXT, size_hint_x=None, width=dp(80))
        back_btn.bind(on_press=lambda x: self.go_back())
        top_bar.add_widget(back_btn)
        
        title = Label(text='客户档案', font_size=sp(18), bold=True, color=COLOR_TEXT)
        top_bar.add_widget(title)
        
        add_btn = ModernButton(text='+ 新增', bg_color=COLOR_SUCCESS, size_hint_x=None, width=dp(80))
        add_btn.bind(on_press=lambda x: self.show_add_form())
        top_bar.add_widget(add_btn)
        self.main_layout.add_widget(top_bar)
        
        search_bar = BoxLayout(size_hint_y=None, height=dp(44), spacing=dp(8))
        self.search_input = ModernTextInput(hint_text='搜索客户名称/电话...', multiline=False, size_hint_x=0.65, size_hint_y=None, height=dp(44))
        self.search_input.bind(on_text_validate=self.do_search)
        search_bar.add_widget(self.search_input)
        
        search_btn = ModernButton(text='搜索', bg_color=COLOR_PRIMARY, size_hint_x=None, width=dp(60), size_hint_y=None, height=dp(44))
        search_btn.bind(on_press=lambda x: self.do_search())
        search_bar.add_widget(search_btn)
        
        reset_btn = ModernButton(text='重置', bg_color=COLOR_GRAY, text_color=COLOR_TEXT, size_hint_x=None, width=dp(60), size_hint_y=None, height=dp(44))
        reset_btn.bind(on_press=lambda x: self.load_customers())
        search_bar.add_widget(reset_btn)
        self.main_layout.add_widget(search_bar)
        
        self.scroll = ScrollView(size_hint_y=1)
        self.list_layout = BoxLayout(orientation='vertical', spacing=dp(10), size_hint_y=None)
        self.list_layout.bind(minimum_height=self.list_layout.setter('height'))
        self.scroll.add_widget(self.list_layout)
        self.main_layout.add_widget(self.scroll)
        self.add_widget(self.main_layout)
    
    def go_back(self):
        self.manager.transition.direction = 'right'
        self.manager.current = 'dashboard'
    
    def do_search(self, *args):
        keyword = self.search_input.text.strip()
        if keyword and App.get_running_app().db:
            customers = App.get_running_app().db.search_customers(keyword)
            self._populate_list(customers)
        else:
            self.load_customers()
    
    def load_customers(self):
        if App.get_running_app().db:
            customers = App.get_running_app().db.get_all_customers()
            self._populate_list(customers)
    
    def _populate_list(self, customers):
        self.list_layout.clear_widgets()
        if not customers:
            self.list_layout.add_widget(Label(text='暂无客户数据', font_size=sp(14), color=COLOR_TEXT_SUB, size_hint_y=None, height=dp(60)))
            return
        for c in customers:
            balance = App.get_running_app().db.get_customer_balance(c['id'])
            item = CustomerItem(customer_id=c['id'], customer_name=c['name'], phone=c.get('phone', ''), balance=str(balance))
            item.bind(on_touch_down=lambda w, t, cid=c['id']: self._on_item_tap(w, t, cid))
            self.list_layout.add_widget(item)
    
    def _on_item_tap(self, widget, touch, customer_id):
        if widget.collide_point(*touch.pos):
            self.show_customer_detail(customer_id)
    
    def show_customer_detail(self, customer_id):
        db = App.get_running_app().db
        customer = db.get_customer(customer_id)
        if not customer: return
        balance = db.get_customer_balance(customer_id)
        
        content = BoxLayout(orientation='vertical', spacing=dp(10), padding=dp(16))
        info = (f"客户名称: {customer['name']}\n联系人: {customer.get('contact_person', '')}\n"
                f"电话: {customer.get('phone', '')}\n地址: {customer.get('address', '')}\n"
                f"银行账号: {customer.get('bank_account', '')}\n应收余额: ¥{balance:,.2f}\n"
                f"备注: {customer.get('notes', '')}")
        lbl = Label(text=info, font_size=sp(14), halign='left', valign='top', color=COLOR_TEXT)
        lbl.bind(width=lambda instance, value: setattr(instance, 'text_size', (value, None))) 
        content.add_widget(lbl)
        
        btn_layout = BoxLayout(size_hint_y=None, height=dp(44), spacing=dp(10))
        view_btn = ModernButton(text='明细账', bg_color=COLOR_PRIMARY)
        edit_btn = ModernButton(text='编辑', bg_color=COLOR_WARNING)
        del_btn = ModernButton(text='删除', bg_color=COLOR_DANGER)
        
        popup = ModernPopup(title=f'客户详情', content=content, size_hint=(0.9, 0.65))
        view_btn.bind(on_press=lambda x: (popup.dismiss(), self.view_ledger(customer_id, customer['name'])))
        edit_btn.bind(on_press=lambda x: (popup.dismiss(), self.show_edit_form(customer_id)))
        del_btn.bind(on_press=lambda x: self.confirm_delete(customer_id, customer['name'], popup))
        
        btn_layout.add_widget(view_btn)
        btn_layout.add_widget(edit_btn)
        btn_layout.add_widget(del_btn)
        content.add_widget(btn_layout)
        popup.open()
    
    def view_ledger(self, customer_id, customer_name):
        ledger_screen = self.manager.get_screen('ledger')
        ledger_screen.set_customer(customer_id, customer_name)
        self.manager.transition.direction = 'left'
        self.manager.current = 'ledger'
    
    def confirm_delete(self, customer_id, name, parent_popup):
        parent_popup.dismiss()
        content = BoxLayout(orientation='vertical', spacing=dp(10), padding=dp(16))
        lbl = Label(text=f'确定删除客户 "{name}" 吗？\n该客户的所有收款回款记录也会被删除！', font_size=sp(14), color=COLOR_TEXT, halign='center')
        lbl.bind(width=lambda instance, value: setattr(instance, 'text_size', (value, None)))
        content.add_widget(lbl)
        
        btn_layout = BoxLayout(size_hint_y=None, height=dp(44), spacing=dp(8))
        popup = ModernPopup(title='确认删除', content=content, size_hint=(0.85, 0.35))
        yes_btn = ModernButton(text='确定删除', bg_color=COLOR_DANGER)
        no_btn = ModernButton(text='取消', bg_color=COLOR_GRAY, text_color=COLOR_TEXT)
        
        yes_btn.bind(on_press=lambda x: (App.get_running_app().db.delete_customer(customer_id), popup.dismiss(), self.load_customers()))
        no_btn.bind(on_press=lambda x: popup.dismiss())
        
        btn_layout.add_widget(yes_btn)
        btn_layout.add_widget(no_btn)
        content.add_widget(btn_layout)
        popup.open()
    
    def show_add_form(self):
        self._show_form()
    
    def show_edit_form(self, customer_id):
        customer = App.get_running_app().db.get_customer(customer_id)
        self._show_form(customer)
    
    def _show_form(self, customer=None):
        is_edit = customer is not None
        content = BoxLayout(orientation='vertical', spacing=dp(10), padding=dp(16))
        scroll = ScrollView()
        form = BoxLayout(orientation='vertical', spacing=dp(10), size_hint_y=None)
        form.bind(minimum_height=form.setter('height'))
        
        fields = {}
        field_defs = [('name', '客户名称 *', ''), ('contact_person', '联系人', ''), ('phone', '电话', ''), ('address', '地址', ''), ('bank_account', '银行账号', ''), ('notes', '备注', '')]
        
        for key, label_text, default in field_defs:
            if is_edit: default = customer.get(key, '')
            lbl = Label(text=label_text, font_size=sp(13), size_hint_y=None, height=dp(24), halign='left', color=COLOR_TEXT)
            lbl.bind(width=lambda instance, value: setattr(instance, 'text_size', (value, None)))
            form.add_widget(lbl)
            
            ti = ModernTextInput(text=str(default) if default else '', multiline=(key in ['address', 'notes']), size_hint_y=None, height=dp(44) if key not in ['address', 'notes'] else dp(70))
            form.add_widget(ti)
            fields[key] = ti
        
        scroll.add_widget(form)
        content.add_widget(scroll)
        
        btn_layout = BoxLayout(size_hint_y=None, height=dp(44), spacing=dp(10))
        popup = ModernPopup(title='编辑客户' if is_edit else '新增客户', content=content, size_hint=(0.9, 0.8))
        
        save_btn = ModernButton(text='保存', bg_color=COLOR_SUCCESS)
        cancel_btn = ModernButton(text='取消', bg_color=COLOR_GRAY, text_color=COLOR_TEXT)
        
        def do_save(*args):
            db = App.get_running_app().db
            name = fields['name'].text.strip()
            if not name:
                err_popup = ModernPopup(title='错误', content=Label(text='客户名称不能为空！', color=COLOR_DANGER), size_hint=(0.75, 0.25))
                err_popup.open()
                return
            data = {k: v.text.strip() for k, v in fields.items()}
            if is_edit: db.update_customer(customer['id'], **data)
            else: db.add_customer(**data)
            popup.dismiss()
            self.load_customers()
        
        save_btn.bind(on_press=do_save)
        cancel_btn.bind(on_press=lambda x: popup.dismiss())
        btn_layout.add_widget(save_btn)
        btn_layout.add_widget(cancel_btn)
        content.add_widget(btn_layout)
        popup.open()
    
    def on_enter(self):
        self.load_customers()


class ReceivableScreen(Screen):
    def __init__(self, **kwargs):
        super().__init__(**kwargs)
        self.selected_month = datetime.now().strftime('%Y-%m')
        self.main_layout = BoxLayout(orientation='vertical', padding=dp(16), spacing=dp(12))
        
        top_bar = BoxLayout(size_hint_y=None, height=dp(44), spacing=dp(8))
        back_btn = ModernButton(text='← 返回', bg_color=COLOR_GRAY, text_color=COLOR_TEXT, size_hint_x=None, width=dp(80))
        back_btn.bind(on_press=lambda x: self.go_back())
        top_bar.add_widget(back_btn)
        
        title = Label(text='收款记录', font_size=sp(18), bold=True, color=COLOR_TEXT)
        top_bar.add_widget(title)
        
        add_btn = ModernButton(text='+ 新增', bg_color=COLOR_SUCCESS, size_hint_x=None, width=dp(80))
        add_btn.bind(on_press=lambda x: self.show_add_form())
        top_bar.add_widget(add_btn)
        self.main_layout.add_widget(top_bar)
        
        filter_bar = BoxLayout(size_hint_y=None, height=dp(40), spacing=dp(10))
        filter_bar.add_widget(Label(text='筛选月份:', font_size=sp(13), size_hint_x=None, width=dp(60), color=COLOR_TEXT))
        self.month_spinner = ModernSpinner(text=self.selected_month, values=['全部', self.selected_month], size_hint_x=0.5, height=dp(40))
        self.month_spinner.bind(text=self.on_month_changed)
        filter_bar.add_widget(self.month_spinner)
        filter_bar.add_widget(Label())
        self.main_layout.add_widget(filter_bar)
        
        self.scroll = ScrollView()
        self.list_layout = BoxLayout(orientation='vertical', spacing=dp(8), size_hint_y=None)
        self.list_layout.bind(minimum_height=self.list_layout.setter('height'))
        self.scroll.add_widget(self.list_layout)
        self.main_layout.add_widget(self.scroll)
        self.add_widget(self.main_layout)
        
    def on_month_changed(self, spinner, text):
        self.selected_month = text
        self.load_records()
    
    def go_back(self):
        self.manager.transition.direction = 'right'
        self.manager.current = 'dashboard'
        
    def update_spinner_values(self):
        db = App.get_running_app().db
        if not db: return
        records = db.get_all_receivables()
        months = set()
        for r in records:
            created = str(r.get('created_at', ''))
            if len(created) >= 7: months.add(created[:7])
            due = str(r.get('due_date', ''))
            if len(due) >= 7: months.add(due[:7])
            
        current_ym = datetime.now().strftime('%Y-%m')
        months.add(current_ym)
        sorted_months = sorted(list(months), reverse=True)
        
        new_values = ['全部'] + sorted_months
        self.month_spinner.values = new_values
        
        if self.month_spinner.text not in new_values:
            self.month_spinner.text = current_ym
        self.selected_month = self.month_spinner.text
    
    def load_records(self):
        db = App.get_running_app().db
        if not db: return
        self.list_layout.clear_widgets()
        all_records = db.get_all_receivables()
        
        if self.selected_month == '全部':
            records = all_records
        else:
            records = [r for r in all_records if self.selected_month in str(r.get('created_at', '')) or self.selected_month in str(r.get('due_date', ''))]
            
        if not records:
            self.list_layout.add_widget(Label(text='该月份暂无收款记录', font_size=sp(14), color=COLOR_TEXT_SUB, size_hint_y=None, height=dp(60)))
            return
        
        for r in records:
            item = BoxLayout(size_hint_y=None, height=dp(65), padding=[dp(12), dp(8)], spacing=dp(10))
            with item.canvas.before:
                Color(1, 1, 1, 1)
                RoundedRectangle(radius=[dp(10)], pos=item.pos, size=item.size)
            item.bind(pos=lambda w, v: setattr(w.canvas.before.children[-1], 'pos', v), size=lambda w, v: setattr(w.canvas.before.children[-1], 'size', v))
            
            info = BoxLayout(orientation='vertical', size_hint_x=0.65, spacing=dp(4))
            name_lbl = Label(text=r['customer_name'], font_size=sp(14), bold=True, color=COLOR_TEXT, halign='left')
            name_lbl.bind(texture_size=name_lbl.setter('text_size'))
            desc_lbl = Label(text=f"{r.get('invoice_no', '')} | {r.get('description', '')} | 到期:{r.get('due_date', '未设')}", font_size=sp(11), color=COLOR_TEXT_SUB, halign='left')
            desc_lbl.bind(texture_size=desc_lbl.setter('text_size'))
            info.add_widget(name_lbl)
            info.add_widget(desc_lbl)
            
            amount_lbl = Label(text=f"¥{r['amount']:,.2f}", font_size=sp(16), bold=True, color=COLOR_WARNING, size_hint_x=0.35, halign='right')
            amount_lbl.bind(texture_size=amount_lbl.setter('text_size'))
            
            item.add_widget(info)
            item.add_widget(amount_lbl)
            item.bind(on_touch_down=lambda w, t, rid=r['id']: self._on_tap(w, t, rid, r))
            self.list_layout.add_widget(item)
    
    def _on_tap(self, widget, touch, record_id, record):
        if widget.collide_point(*touch.pos):
            self.show_detail(record_id, record)
    
    def show_detail(self, record_id, record):
        content = BoxLayout(orientation='vertical', spacing=dp(10), padding=dp(16))
        info = (f"客户: {record['customer_name']}\n金额: ¥{record['amount']:,.2f}\n"
                f"发票号: {record.get('invoice_no', '')}\n摘要: {record.get('description', '')}\n"
                f"到期日: {record.get('due_date', '未设')}\n创建时间: {record.get('created_at', '')}")
        lbl = Label(text=info, font_size=sp(14), halign='left', color=COLOR_TEXT)
        lbl.bind(width=lambda instance, value: setattr(instance, 'text_size', (value, None)))
        content.add_widget(lbl)
        
        btn_layout = BoxLayout(size_hint_y=None, height=dp(44), spacing=dp(10))
        popup = ModernPopup(title='收款记录详情', content=content, size_hint=(0.85, 0.55))
        
        del_btn = ModernButton(text='删除', bg_color=COLOR_DANGER)
        close_btn = ModernButton(text='关闭', bg_color=COLOR_GRAY, text_color=COLOR_TEXT)
        
        del_btn.bind(on_press=lambda x: (App.get_running_app().db.delete_receivable(record_id), popup.dismiss(), self.load_records()))
        close_btn.bind(on_press=lambda x: popup.dismiss())
        btn_layout.add_widget(del_btn)
        btn_layout.add_widget(close_btn)
        content.add_widget(btn_layout)
        popup.open()
    
    def show_add_form(self):
        db = App.get_running_app().db
        if not db: return
        customers = db.get_all_customers()
        if not customers:
            popup = ModernPopup(title='提示', content=Label(text='请先添加客户！', color=COLOR_TEXT), size_hint=(0.75, 0.25))
            popup.open(); return
        
        content = BoxLayout(orientation='vertical', spacing=dp(10), padding=dp(16))
        
        def add_field(label_text, widget):
            lbl = Label(text=label_text, font_size=sp(13), size_hint_y=None, height=dp(24), halign='left', color=COLOR_TEXT)
            lbl.bind(width=lambda instance, value: setattr(instance, 'text_size', (value, None)))
            content.add_widget(lbl)
            content.add_widget(widget)

        customer_spinner = ModernSpinner(text='请选择客户', values=[c['name'] for c in customers], size_hint_y=None, height=dp(40))
        add_field('选择客户 *', customer_spinner)
        
        amount_input = ModernTextInput(input_filter='float', hint_text='请输入金额', size_hint_y=None, height=dp(40))
        add_field('金额 *', amount_input)
        
        invoice_input = ModernTextInput(size_hint_y=None, height=dp(40))
        add_field('发票号/单号', invoice_input)
        
        desc_input = ModernTextInput(size_hint_y=None, height=dp(40))
        add_field('摘要', desc_input)
        
        due_input = ModernTextInput(text=datetime.now().strftime('%Y-%m-%d'), readonly=True, size_hint_y=None, height=dp(40))
        def open_due_calendar(w, touch):
            if w.collide_point(*touch.pos):
                CalendarPopup(callback=lambda d: setattr(due_input, 'text', d), initial_date_str=due_input.text).open()
                return True
        due_input.bind(on_touch_down=open_due_calendar)
        add_field('到期日', due_input)
        
        btn_layout = BoxLayout(size_hint_y=None, height=dp(44), spacing=dp(10))
        popup = ModernPopup(title='新增收款记录', content=content, size_hint=(0.9, 0.8))
        
        def do_save(*args):
            if customer_spinner.text == '请选择客户':
                err = ModernPopup(title='错误', content=Label(text='请选择客户！', color=COLOR_DANGER), size_hint=(0.75, 0.25))
                err.open(); return
            try: amount = float(amount_input.text)
            except:
                err = ModernPopup(title='错误', content=Label(text='请输入有效金额！', color=COLOR_DANGER), size_hint=(0.75, 0.25))
                err.open(); return
            customer_id = next((c['id'] for c in customers if c['name'] == customer_spinner.text), None)
            db.add_receivable(customer_id, amount, desc_input.text.strip(), invoice_input.text.strip(), due_input.text)
            popup.dismiss()
            self.update_spinner_values()
            self.load_records()
        
        save_btn = ModernButton(text='保存', bg_color=COLOR_SUCCESS)
        cancel_btn = ModernButton(text='取消', bg_color=COLOR_GRAY, text_color=COLOR_TEXT)
        save_btn.bind(on_press=do_save)
        cancel_btn.bind(on_press=lambda x: popup.dismiss())
        btn_layout.add_widget(save_btn)
        btn_layout.add_widget(cancel_btn)
        content.add_widget(btn_layout)
        popup.open()
    
    def on_enter(self):
        self.update_spinner_values()
        self.load_records()


class PaymentScreen(Screen):
    def __init__(self, **kwargs):
        super().__init__(**kwargs)
        self.selected_month = datetime.now().strftime('%Y-%m')
        self.main_layout = BoxLayout(orientation='vertical', padding=dp(16), spacing=dp(12))
        
        top_bar = BoxLayout(size_hint_y=None, height=dp(44), spacing=dp(8))
        back_btn = ModernButton(text='← 返回', bg_color=COLOR_GRAY, text_color=COLOR_TEXT, size_hint_x=None, width=dp(80))
        back_btn.bind(on_press=lambda x: self.go_back())
        top_bar.add_widget(back_btn)
        
        title = Label(text='回款记录', font_size=sp(18), bold=True, color=COLOR_TEXT)
        top_bar.add_widget(title)
        
        add_btn = ModernButton(text='+ 新增', bg_color=COLOR_SUCCESS, size_hint_x=None, width=dp(80))
        add_btn.bind(on_press=lambda x: self.show_add_form())
        top_bar.add_widget(add_btn)
        self.main_layout.add_widget(top_bar)
        
        filter_bar = BoxLayout(size_hint_y=None, height=dp(40), spacing=dp(10))
        filter_bar.add_widget(Label(text='筛选月份:', font_size=sp(13), size_hint_x=None, width=dp(60), color=COLOR_TEXT))
        self.month_spinner = ModernSpinner(text=self.selected_month, values=['全部', self.selected_month], size_hint_x=0.5, height=dp(40))
        self.month_spinner.bind(text=self.on_month_changed)
        filter_bar.add_widget(self.month_spinner)
        filter_bar.add_widget(Label())
        self.main_layout.add_widget(filter_bar)
        
        self.scroll = ScrollView()
        self.list_layout = BoxLayout(orientation='vertical', spacing=dp(8), size_hint_y=None)
        self.list_layout.bind(minimum_height=self.list_layout.setter('height'))
        self.scroll.add_widget(self.list_layout)
        self.main_layout.add_widget(self.scroll)
        self.add_widget(self.main_layout)
        
    def on_month_changed(self, spinner, text):
        self.selected_month = text
        self.load_records()
    
    def go_back(self):
        self.manager.transition.direction = 'right'
        self.manager.current = 'dashboard'
        
    def update_spinner_values(self):
        db = App.get_running_app().db
        if not db: return
        records = db.get_all_payments()
        months = set()
        for r in records:
            pdate = str(r.get('payment_date', ''))
            if len(pdate) >= 7: months.add(pdate[:7])
            cdate = str(r.get('created_at', ''))
            if len(cdate) >= 7: months.add(cdate[:7])
            
        current_ym = datetime.now().strftime('%Y-%m')
        months.add(current_ym)
        sorted_months = sorted(list(months), reverse=True)
        
        new_values = ['全部'] + sorted_months
        self.month_spinner.values = new_values
        
        if self.month_spinner.text not in new_values:
            self.month_spinner.text = current_ym
        self.selected_month = self.month_spinner.text
        
    def load_records(self):
        db = App.get_running_app().db
        if not db: return
        self.list_layout.clear_widgets()
        all_records = db.get_all_payments()
        
        if self.selected_month == '全部':
            records = all_records
        else:
            records = [r for r in all_records if self.selected_month in str(r.get('payment_date', '')) or self.selected_month in str(r.get('created_at', ''))]
            
        if not records:
            self.list_layout.add_widget(Label(text='该月份暂无回款记录', font_size=sp(14), color=COLOR_TEXT_SUB, size_hint_y=None, height=dp(60)))
            return
        
        for r in records:
            item = BoxLayout(size_hint_y=None, height=dp(65), padding=[dp(12), dp(8)], spacing=dp(10))
            with item.canvas.before:
                Color(1, 1, 1, 1)
                RoundedRectangle(radius=[dp(10)], pos=item.pos, size=item.size)
            item.bind(pos=lambda w, v: setattr(w.canvas.before.children[-1], 'pos', v), size=lambda w, v: setattr(w.canvas.before.children[-1], 'size', v))
            
            info = BoxLayout(orientation='vertical', size_hint_x=0.65, spacing=dp(4))
            name_lbl = Label(text=r['customer_name'], font_size=sp(14), bold=True, color=COLOR_TEXT, halign='left')
            name_lbl.bind(texture_size=name_lbl.setter('text_size'))
            desc_lbl = Label(text=f"{r['payment_date']} | {r.get('payment_method', '')} | {r.get('receipt_no', '')}", font_size=sp(11), color=COLOR_TEXT_SUB, halign='left')
            desc_lbl.bind(texture_size=desc_lbl.setter('text_size'))
            info.add_widget(name_lbl)
            info.add_widget(desc_lbl)
            
            amount_lbl = Label(text=f"¥{r['amount']:,.2f}", font_size=sp(16), bold=True, color=COLOR_SUCCESS, size_hint_x=0.35, halign='right')
            amount_lbl.bind(texture_size=amount_lbl.setter('text_size'))
            
            item.add_widget(info)
            item.add_widget(amount_lbl)
            item.bind(on_touch_down=lambda w, t, rid=r['id']: self._on_tap(w, t, rid, r))
            self.list_layout.add_widget(item)
    
    def _on_tap(self, widget, touch, record_id, record):
        if widget.collide_point(*touch.pos):
            self.show_detail(record_id, record)
    
    def show_detail(self, record_id, record):
        content = BoxLayout(orientation='vertical', spacing=dp(10), padding=dp(16))
        info = (f"客户: {record['customer_name']}\n金额: ¥{record['amount']:,.2f}\n"
                f"回款日期: {record['payment_date']}\n回款方式: {record.get('payment_method', '')}\n"
                f"收据号: {record.get('receipt_no', '')}\n备注: {record.get('notes', '')}")
        lbl = Label(text=info, font_size=sp(14), halign='left', color=COLOR_TEXT)
        lbl.bind(width=lambda instance, value: setattr(instance, 'text_size', (value, None)))
        content.add_widget(lbl)
        
        btn_layout = BoxLayout(size_hint_y=None, height=dp(44), spacing=dp(10))
        popup = ModernPopup(title='回款记录详情', content=content, size_hint=(0.85, 0.55))
        
        del_btn = ModernButton(text='删除', bg_color=COLOR_DANGER)
        close_btn = ModernButton(text='关闭', bg_color=COLOR_GRAY, text_color=COLOR_TEXT)
        
        del_btn.bind(on_press=lambda x: (App.get_running_app().db.delete_payment(record_id), popup.dismiss(), self.load_records()))
        close_btn.bind(on_press=lambda x: popup.dismiss())
        btn_layout.add_widget(del_btn)
        btn_layout.add_widget(close_btn)
        content.add_widget(btn_layout)
        popup.open()
    
    def show_add_form(self):
        db = App.get_running_app().db
        if not db: return
        customers = db.get_all_customers()
        if not customers:
            popup = ModernPopup(title='提示', content=Label(text='请先添加客户！', color=COLOR_TEXT), size_hint=(0.75, 0.25))
            popup.open(); return
        
        content = BoxLayout(orientation='vertical', spacing=dp(10), padding=dp(16))
        
        def add_field(label_text, widget):
            lbl = Label(text=label_text, font_size=sp(13), size_hint_y=None, height=dp(24), halign='left', color=COLOR_TEXT)
            lbl.bind(width=lambda instance, value: setattr(instance, 'text_size', (value, None)))
            content.add_widget(lbl)
            content.add_widget(widget)

        customer_spinner = ModernSpinner(text='请选择客户', values=[c['name'] for c in customers], size_hint_y=None, height=dp(40))
        add_field('选择客户 *', customer_spinner)
        
        amount_input = ModernTextInput(input_filter='float', hint_text='请输入回款金额', size_hint_y=None, height=dp(40))
        add_field('回款金额 *', amount_input)
        
        date_input = ModernTextInput(text=datetime.now().strftime('%Y-%m-%d'), readonly=True, size_hint_y=None, height=dp(40))
        def open_date_calendar(w, touch):
            if w.collide_point(*touch.pos):
                CalendarPopup(callback=lambda d: setattr(date_input, 'text', d), initial_date_str=date_input.text).open()
                return True
        date_input.bind(on_touch_down=open_date_calendar)
        add_field('回款日期', date_input)
        
        method_spinner = ModernSpinner(text='银行转账', values=['银行转账', '现金', '微信', '支付宝', '支票', '其他'], size_hint_y=None, height=dp(40))
        add_field('回款方式', method_spinner)
        
        receipt_input = ModernTextInput(size_hint_y=None, height=dp(40))
        add_field('收据号/凭证号', receipt_input)
        
        notes_input = ModernTextInput(size_hint_y=None, height=dp(40))
        add_field('备注', notes_input)
        
        btn_layout = BoxLayout(size_hint_y=None, height=dp(44), spacing=dp(10))
        popup = ModernPopup(title='新增回款记录', content=content, size_hint=(0.9, 0.8))
        
        def do_save(*args):
            if customer_spinner.text == '请选择客户':
                err = ModernPopup(title='错误', content=Label(text='请选择客户！', color=COLOR_DANGER), size_hint=(0.75, 0.25))
                err.open(); return
            try: amount = float(amount_input.text)
            except:
                err = ModernPopup(title='错误', content=Label(text='请输入有效金额！', color=COLOR_DANGER), size_hint=(0.75, 0.25))
                err.open(); return
            customer_id = next((c['id'] for c in customers if c['name'] == customer_spinner.text), None)
            db.add_payment(customer_id, amount, date_input.text, method_spinner.text, receipt_input.text.strip(), notes_input.text.strip())
            popup.dismiss()
            self.update_spinner_values()
            self.load_records()
        
        save_btn = ModernButton(text='保存', bg_color=COLOR_SUCCESS)
        cancel_btn = ModernButton(text='取消', bg_color=COLOR_GRAY, text_color=COLOR_TEXT)
        save_btn.bind(on_press=do_save)
        cancel_btn.bind(on_press=lambda x: popup.dismiss())
        btn_layout.add_widget(save_btn)
        btn_layout.add_widget(cancel_btn)
        content.add_widget(btn_layout)
        popup.open()
    
    def on_enter(self):
        self.update_spinner_values()
        self.load_records()


class LedgerScreen(Screen):
    def __init__(self, **kwargs):
        super().__init__(**kwargs)
        self.current_customer_id = None
        self.current_customer_name = ''
        
        self.main_layout = BoxLayout(orientation='vertical', padding=dp(16), spacing=dp(12))
        
        top_bar = BoxLayout(size_hint_y=None, height=dp(44), spacing=dp(8))
        back_btn = ModernButton(text='← 返回', bg_color=COLOR_GRAY, text_color=COLOR_TEXT, size_hint_x=None, width=dp(80))
        back_btn.bind(on_press=lambda x: self.go_back())
        top_bar.add_widget(back_btn)
        
        self.title_label = Label(text='客户明细账', font_size=sp(18), bold=True, color=COLOR_TEXT)
        top_bar.add_widget(self.title_label)
        
        export_btn = ModernButton(text='导出', bg_color=COLOR_SUCCESS, size_hint_x=None, width=dp(80))
        export_btn.bind(on_press=lambda x: self.do_export())
        top_bar.add_widget(export_btn)
        self.main_layout.add_widget(top_bar)
        
        select_bar = BoxLayout(size_hint_y=None, height=dp(44), spacing=dp(8))
        select_bar.add_widget(Label(text='客户:', font_size=sp(13), size_hint_x=None, width=dp(40), color=COLOR_TEXT))
        self.customer_spinner = ModernSpinner(text='请选择客户', values=[], size_hint_x=0.7, height=dp(44))
        self.customer_spinner.bind(text=self.on_customer_selected)
        select_bar.add_widget(self.customer_spinner)
        
        refresh_btn = ModernButton(text='查询', bg_color=COLOR_PRIMARY, size_hint_x=None, width=dp(60))
        refresh_btn.bind(on_press=lambda x: self.load_ledger())
        select_bar.add_widget(refresh_btn)
        self.main_layout.add_widget(select_bar)
        
        self.summary_label = Label(text='', font_size=sp(13), color=COLOR_TEXT, size_hint_y=None, height=dp(30), halign='left')
        self.summary_label.bind(width=lambda instance, value: setattr(instance, 'text_size', (value, None)))
        self.main_layout.add_widget(self.summary_label)
        
        self.scroll = ScrollView()
        self.list_layout = BoxLayout(orientation='vertical', spacing=dp(4), size_hint_y=None)
        self.list_layout.bind(minimum_height=self.list_layout.setter('height'))
        self.scroll.add_widget(self.list_layout)
        self.main_layout.add_widget(self.scroll)
        self.add_widget(self.main_layout)
    
    def go_back(self):
        self.manager.transition.direction = 'right'
        self.manager.current = 'dashboard'
    
    def set_customer(self, customer_id, customer_name):
        self.current_customer_id = customer_id
        self.current_customer_name = customer_name
        self.title_label.text = f'{customer_name} - 明细账'
    
    def on_customer_selected(self, spinner, text):
        db = App.get_running_app().db
        if db and text != '请选择客户':
            customers = db.get_all_customers()
            for c in customers:
                if c['name'] == text:
                    self.current_customer_id = c['id']
                    self.current_customer_name = c['name']
                    self.load_ledger()
                    break
    
    def load_ledger(self):
        db = App.get_running_app().db
        if not db or not self.current_customer_id: return
        self.list_layout.clear_widgets()
        ledger = db.get_customer_ledger(self.current_customer_id)
        
        if not ledger:
            self.list_layout.add_widget(Label(text='暂无明细记录', font_size=sp(14), color=COLOR_TEXT_SUB, size_hint_y=None, height=dp(60)))
            self.summary_label.text = ''
            return
        
        header = BoxLayout(size_hint_y=None, height=dp(32), padding=[dp(8), 0])
        with header.canvas.before:
            Color(*COLOR_PRIMARY)
            Rectangle(pos=header.pos, size=header.size)
        header.bind(pos=lambda w, v: setattr(w.canvas.before.children[-1], 'pos', v), size=lambda w, v: setattr(w.canvas.before.children[-1], 'size', v))
        
        for text, width in [('日期', 0.2), ('类型', 0.15), ('摘要', 0.25), ('金额', 0.2), ('余额', 0.2)]:
            lbl = Label(text=text, font_size=sp(12), bold=True, color=(1, 1, 1, 1), size_hint_x=width, halign='center')
            lbl.bind(texture_size=lbl.setter('text_size'))
            header.add_widget(lbl)
        self.list_layout.add_widget(header)
        
        total_recv = 0
        total_pay = 0
        
        for item in ledger:
            row = BoxLayout(size_hint_y=None, height=dp(35), padding=[dp(8), 0])
            if item['type'] == 'receivable':
                with row.canvas.before:
                    Color(1, 0.98, 0.93, 1)
                    Rectangle(pos=row.pos, size=row.size)
                row.bind(pos=lambda w, v: setattr(w.canvas.before.children[-1], 'pos', v), size=lambda w, v: setattr(w.canvas.before.children[-1], 'size', v))
                type_text = '收款'
                total_recv += item['amount']
            else:
                with row.canvas.before:
                    Color(0.93, 0.97, 0.93, 1)
                    Rectangle(pos=row.pos, size=row.size)
                row.bind(pos=lambda w, v: setattr(w.canvas.before.children[-1], 'pos', v), size=lambda w, v: setattr(w.canvas.before.children[-1], 'size', v))
                type_text = '回款'
                total_pay += item['amount']
            
            memo = item.get('memo', '') or item.get('ref_no', '')
            if len(memo) > 12: memo = memo[:12] + '...'
            
            values = [(item['date'], 0.2), (type_text, 0.15), (memo, 0.25), (f"¥{item['amount']:,.2f}", 0.2), (f"¥{item['balance']:,.2f}", 0.2)]
            for text, width in values:
                lbl = Label(text=text, font_size=sp(11), color=COLOR_TEXT, size_hint_x=width, halign='center')
                lbl.bind(texture_size=lbl.setter('text_size'))
                row.add_widget(lbl)
            
            self.list_layout.add_widget(row)
        
        balance = db.get_customer_balance(self.current_customer_id)
        self.summary_label.text = f"应收: ¥{total_recv:,.2f} | 回款: ¥{total_pay:,.2f} | 未回款: ¥{balance:,.2f}"
    
    def do_export(self):
        db = App.get_running_app().db
        if not db or not self.current_customer_id:
            show_msg_popup('提示', '请先选择客户！')
            return
        
        if not HAS_OPENPYXL:
            show_msg_popup('提示', '需要安装openpyxl库', is_error=True)
            return
        
        ledger = db.get_customer_ledger(self.current_customer_id)
        output_dir = get_export_dir()
        os.makedirs(output_dir, exist_ok=True)
        
        filepath, error = export_customer_ledger(self.current_customer_name, ledger, output_dir)
        if error:
            show_msg_popup('导出失败', error, is_error=True)
        else:
            show_msg_popup('导出成功', f'已保存到:\n{filepath}')
    
    def on_enter(self):
        db = App.get_running_app().db
        if db:
            customers = db.get_all_customers()
            self.customer_spinner.values = [c['name'] for c in customers]
            if self.current_customer_name:
                self.customer_spinner.text = self.current_customer_name
                self.load_ledger()


class OverdueScreen(Screen):
    def __init__(self, **kwargs):
        super().__init__(**kwargs)
        self.main_layout = BoxLayout(orientation='vertical', padding=dp(16), spacing=dp(12))
        
        top_bar = BoxLayout(size_hint_y=None, height=dp(44), spacing=dp(8))
        back_btn = ModernButton(text='← 返回', bg_color=COLOR_GRAY, text_color=COLOR_TEXT, size_hint_x=None, width=dp(80))
        back_btn.bind(on_press=lambda x: self.go_back())
        top_bar.add_widget(back_btn)
        
        title = Label(text='应收概览', font_size=sp(18), bold=True, color=COLOR_DANGER)
        top_bar.add_widget(title)
        
        export_btn = ModernButton(text='导出', bg_color=COLOR_SUCCESS, size_hint_x=None, width=dp(80))
        export_btn.bind(on_press=lambda x: self.do_export())
        top_bar.add_widget(export_btn)
        self.main_layout.add_widget(top_bar)
        
        self.total_label = Label(text='', font_size=sp(14), bold=True, color=COLOR_DANGER, size_hint_y=None, height=dp(35), halign='center')
        self.total_label.bind(texture_size=self.total_label.setter('text_size'))
        self.main_layout.add_widget(self.total_label)
        
        self.scroll = ScrollView()
        self.list_layout = BoxLayout(orientation='vertical', spacing=dp(6), size_hint_y=None)
        self.list_layout.bind(minimum_height=self.list_layout.setter('height'))
        self.scroll.add_widget(self.list_layout)
        self.main_layout.add_widget(self.scroll)
        self.add_widget(self.main_layout)
    
    def go_back(self):
        self.manager.transition.direction = 'right'
        self.manager.current = 'dashboard'
    
    def load_data(self):
        db = App.get_running_app().db
        if not db: return
        self.list_layout.clear_widgets()
        data = db.get_overdue_summary()
        
        self.total_label.text = f"未回款总额: ¥{data['total_overdue']:,.2f} | {len(data['customers'])} 个客户"
        
        if not data['customers']:
            self.list_layout.add_widget(Label(text='所有客户款项已结清！', font_size=sp(16), color=COLOR_SUCCESS, size_hint_y=None, height=dp(80)))
            return
        
        header = BoxLayout(size_hint_y=None, height=dp(32), padding=[dp(8), 0])
        with header.canvas.before:
            Color(*COLOR_DANGER)
            Rectangle(pos=header.pos, size=header.size)
        header.bind(pos=lambda w, v: setattr(w.canvas.before.children[-1], 'pos', v), size=lambda w, v: setattr(w.canvas.before.children[-1], 'size', v))
        
        for text, width in [('客户名称', 0.25), ('应收', 0.2), ('已回款', 0.2), ('未回款', 0.2), ('电话', 0.15)]:
            lbl = Label(text=text, font_size=sp(11), bold=True, color=(1, 1, 1, 1), size_hint_x=width, halign='center')
            lbl.bind(texture_size=lbl.setter('text_size'))
            header.add_widget(lbl)
        self.list_layout.add_widget(header)
        
        sorted_customers = sorted(data['customers'], key=lambda x: x['balance'], reverse=True)
        for item in sorted_customers:
            row = BoxLayout(size_hint_y=None, height=dp(40), padding=[dp(8), 0])
            
            if item['balance'] > 100000: bg_color = (1, 0.9, 0.9, 1)
            elif item['balance'] > 10000: bg_color = (1, 0.95, 0.88, 1)
            else: bg_color = (1, 0.98, 0.93, 1)
            
            with row.canvas.before:
                Color(*bg_color)
                Rectangle(pos=row.pos, size=row.size)
            row.bind(pos=lambda w, v: setattr(w.canvas.before.children[-1], 'pos', v), size=lambda w, v: setattr(w.canvas.before.children[-1], 'size', v))
            
            values = [
                (item['customer_name'], 0.25, COLOR_TEXT, False),
                (f"¥{item['total_receivable']:,.0f}", 0.2, COLOR_TEXT_SUB, False),
                (f"¥{item['total_payment']:,.0f}", 0.2, COLOR_SUCCESS, False),
                (f"¥{item['balance']:,.2f}", 0.2, COLOR_DANGER, True),
                (item.get('phone', ''), 0.15, COLOR_TEXT_SUB, False),
            ]
            for text, width, color, bold in values:
                lbl = Label(text=text, font_size=sp(11), color=color, size_hint_x=width, halign='center', bold=bold)
                lbl.bind(texture_size=lbl.setter('text_size'))
                row.add_widget(lbl)
            
            row.bind(on_touch_down=lambda w, t, cid=item['customer_id'], cn=item['customer_name']: self._on_tap(w, t, cid, cn))
            self.list_layout.add_widget(row)
    
    def _on_tap(self, widget, touch, customer_id, customer_name):
        if widget.collide_point(*touch.pos):
            ledger_screen = self.manager.get_screen('ledger')
            ledger_screen.set_customer(customer_id, customer_name)
            self.manager.transition.direction = 'left'
            self.manager.current = 'ledger'
    
    def do_export(self):
        db = App.get_running_app().db
        if not db: return
        if not HAS_OPENPYXL:
            show_msg_popup('提示', '需要安装openpyxl库', is_error=True)
            return
        
        data = db.get_overdue_summary()
        output_dir = get_export_dir()
        os.makedirs(output_dir, exist_ok=True)
        
        filepath, error = export_overdue_summary(data, output_dir)
        if error:
            show_msg_popup('导出失败', error, is_error=True)
        else:
            show_msg_popup('导出成功', f'已保存到:\n{filepath}')
    
    def on_enter(self):
        self.load_data()


class ExportScreen(Screen):
    def __init__(self, **kwargs):
        super().__init__(**kwargs)
        layout = BoxLayout(orientation='vertical', padding=dp(16), spacing=dp(12))
        
        top_bar = BoxLayout(size_hint_y=None, height=dp(44), spacing=dp(8))
        back_btn = ModernButton(text='← 返回', bg_color=COLOR_GRAY, text_color=COLOR_TEXT, size_hint_x=None, width=dp(80))
        back_btn.bind(on_press=lambda x: self.go_back())
        top_bar.add_widget(back_btn)
        
        title = Label(text='导出Excel', font_size=sp(18), bold=True, color=COLOR_TEXT)
        top_bar.add_widget(title)
        top_bar.add_widget(Label(size_hint_x=None, width=dp(80)))
        layout.add_widget(top_bar)
        
        layout.add_widget(Label(text='Excel文件将保存到Downloads目录', font_size=sp(13), color=COLOR_TEXT_SUB, size_hint_y=None, height=dp(30)))
        
        btn_layout = BoxLayout(orientation='vertical', spacing=dp(15), padding=[0, dp(20)])
        
        btn1 = ModernButton(text='导出全部记录', bg_color=COLOR_PRIMARY, size_hint_y=None, height=dp(55))
        btn1.bind(on_press=lambda x: self.export_all())
        btn_layout.add_widget(btn1)
        
        btn2 = ModernButton(text='导出应收账款概览', bg_color=COLOR_DANGER, size_hint_y=None, height=dp(55))
        btn2.bind(on_press=lambda x: self.export_overdue())
        btn_layout.add_widget(btn2)
        
        btn3 = ModernButton(text='导出客户明细账', bg_color=COLOR_SUCCESS, size_hint_y=None, height=dp(55))
        btn3.bind(on_press=lambda x: self.export_ledger())
        btn_layout.add_widget(btn3)
        
        layout.add_widget(btn_layout)
        layout.add_widget(Label())
        self.add_widget(layout)
    
    def go_back(self):
        self.manager.transition.direction = 'right'
        self.manager.current = 'dashboard'
    
    def export_all(self):
        db = App.get_running_app().db
        if not HAS_OPENPYXL:
            show_msg_popup('提示', '需要安装openpyxl库', is_error=True)
            return
        
        output_dir = get_export_dir()
        os.makedirs(output_dir, exist_ok=True)
        filepath, error = export_all_records(db, output_dir)
        if error:
            show_msg_popup('导出失败', error, is_error=True)
        else:
            show_msg_popup('导出成功', f'已保存到:\n{filepath}')
    
    def export_overdue(self):
        db = App.get_running_app().db
        if not HAS_OPENPYXL:
            show_msg_popup('提示', '需要安装openpyxl库', is_error=True)
            return
        
        data = db.get_overdue_summary()
        output_dir = get_export_dir()
        os.makedirs(output_dir, exist_ok=True)
        filepath, error = export_overdue_summary(data, output_dir)
        if error:
            show_msg_popup('导出失败', error, is_error=True)
        else:
            show_msg_popup('导出成功', f'已保存到:\n{filepath}')
    
    def export_ledger(self):
        db = App.get_running_app().db
        customers = db.get_all_customers()
        if not customers:
            show_msg_popup('提示', '暂无客户数据')
            return
        
        content = BoxLayout(orientation='vertical', spacing=dp(10), padding=dp(16))
        lbl = Label(text='选择要导出明细账的客户:', font_size=sp(14), color=COLOR_TEXT, halign='left')
        lbl.bind(width=lambda instance, value: setattr(instance, 'text_size', (value, None)))
        content.add_widget(lbl)
        
        spinner = ModernSpinner(text='请选择客户', values=[c['name'] for c in customers], size_hint_y=None, height=dp(40))
        content.add_widget(spinner)
        
        popup = ModernPopup(title='导出客户明细账', content=content, size_hint=(0.85, 0.35))
        
        def do_export(*args):
            if spinner.text == '请选择客户': return
            customer_id = next((c['id'] for c in customers if c['name'] == spinner.text), None)
            customer_name = spinner.text
            
            ledger = db.get_customer_ledger(customer_id)
            output_dir = get_export_dir()
            os.makedirs(output_dir, exist_ok=True)
            filepath, error = export_customer_ledger(customer_name, ledger, output_dir)
            popup.dismiss()
            if error:
                show_msg_popup('导出失败', error, is_error=True)
            else:
                show_msg_popup('导出成功', f'已保存到:\n{filepath}')
        
        btn = ModernButton(text='确认导出', bg_color=COLOR_SUCCESS, size_hint_y=None, height=dp(44))
        btn.bind(on_press=do_export)
        content.add_widget(btn)
        popup.open()


# ==================== 主APP ====================
class CollectionApp(App):
    def build(self):
        self.title = '收款管理系统'
        
        # 实例化数据库
        self.db = Database()
        
        # 【关键提示】：在控制台打印出当前连接的数据库文件绝对路径
        # 如果你看到这里路径变了，说明你之前的测试数据在另一个文件夹里。
        print("\n" + "="*50)
        print(f"📂 当前连接的数据库路径: {os.path.abspath(self.db.db_path)}")
        if os.path.exists(self.db.db_path):
            print(f"📦 数据库文件大小: {os.path.getsize(self.db.db_path)} 字节")
        print("="*50 + "\n")
        
        sm = ScreenManager()
        
        dashboard = DashboardScreen(name='dashboard')
        
        customers = CustomerListScreen(name='customers')
        receivables = ReceivableScreen(name='receivables')
        payments = PaymentScreen(name='payments')
        ledger = LedgerScreen(name='ledger')
        overdue = OverdueScreen(name='overdue')
        export = ExportScreen(name='export')
        
        sm.add_widget(dashboard)
        sm.add_widget(customers)
        sm.add_widget(receivables)
        sm.add_widget(payments)
        sm.add_widget(ledger)
        sm.add_widget(overdue)
        sm.add_widget(export)
        
        return sm

if __name__ == '__main__':
    CollectionApp().run()