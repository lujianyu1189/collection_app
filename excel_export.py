"""
收款管理系统 - Excel导出模块
支持导出客户明细账、应收账款概览等
"""
import os
from datetime import datetime

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False


def export_customer_ledger(customer_name, ledger_data, output_dir=None):
    """导出客户明细账到Excel"""
    if not HAS_OPENPYXL:
        return None, "需要安装openpyxl: pip install openpyxl"
    
    if output_dir is None:
        output_dir = os.path.dirname(os.path.abspath(__file__))
    
    wb = Workbook()
    ws = wb.active
    ws.title = f"{customer_name}-明细账"
    
    # 样式定义
    title_font = Font(name='微软雅黑', size=16, bold=True)
    header_font = Font(name='微软雅黑', size=11, bold=True, color='FFFFFF')
    normal_font = Font(name='微软雅黑', size=10)
    header_fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
    receivable_fill = PatternFill(start_color='FFF2CC', end_color='FFF2CC', fill_type='solid')
    payment_fill = PatternFill(start_color='E2EFDA', end_color='E2EFDA', fill_type='solid')
    thin_border = Border(
        left=Side(style='thin'), right=Side(style='thin'),
        top=Side(style='thin'), bottom=Side(style='thin')
    )
    center_align = Alignment(horizontal='center', vertical='center')
    right_align = Alignment(horizontal='right', vertical='center')
    
    # 标题
    ws.merge_cells('A1:G1')
    ws['A1'] = f"{customer_name} - 收款回款明细账"
    ws['A1'].font = title_font
    ws['A1'].alignment = center_align
    
    # 导出时间
    ws.merge_cells('A2:G2')
    ws['A2'] = f"导出时间: {datetime.now().strftime('%Y-%m-%d %H:%M')}"
    ws['A2'].font = Font(name='微软雅黑', size=9, color='666666')
    ws['A2'].alignment = center_align
    
    # 表头
    headers = ['序号', '日期', '类型', '单号', '摘要', '金额', '余额']
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=4, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.border = thin_border
        cell.alignment = center_align
    
    # 数据行
    for idx, item in enumerate(ledger_data, 1):
        row = idx + 4
        type_text = '收款(应收)' if item['type'] == 'receivable' else '回款'
        fill = receivable_fill if item['type'] == 'receivable' else payment_fill
        
        values = [idx, item['date'], type_text, item.get('ref_no', ''), 
                  item.get('memo', ''), item['amount'], item['balance']]
        
        for col, value in enumerate(values, 1):
            cell = ws.cell(row=row, column=col, value=value)
            cell.font = normal_font
            cell.border = thin_border
            cell.fill = fill
            if col in [6, 7]:
                cell.alignment = right_align
                cell.number_format = '#,##0.00'
            else:
                cell.alignment = center_align
    
    # 列宽
    ws.column_dimensions['A'].width = 8
    ws.column_dimensions['B'].width = 14
    ws.column_dimensions['C'].width = 12
    ws.column_dimensions['D'].width = 16
    ws.column_dimensions['E'].width = 25
    ws.column_dimensions['F'].width = 14
    ws.column_dimensions['G'].width = 14
    
    # 保存
    filename = f"{customer_name}_明细账_{datetime.now().strftime('%Y%m%d')}.xlsx"
    filepath = os.path.join(output_dir, filename)
    wb.save(filepath)
    return filepath, None


def export_overdue_summary(overdue_data, output_dir=None):
    """导出应收账款概览到Excel"""
    if not HAS_OPENPYXL:
        return None, "需要安装openpyxl: pip install openpyxl"
    
    if output_dir is None:
        output_dir = os.path.dirname(os.path.abspath(__file__))
    
    wb = Workbook()
    ws = wb.active
    ws.title = "应收账款概览"
    
    # 样式
    title_font = Font(name='微软雅黑', size=16, bold=True)
    header_font = Font(name='微软雅黑', size=11, bold=True, color='FFFFFF')
    normal_font = Font(name='微软雅黑', size=10)
    header_fill = PatternFill(start_color='C00000', end_color='C00000', fill_type='solid')
    total_fill = PatternFill(start_color='FFC000', end_color='FFC000', fill_type='solid')
    thin_border = Border(
        left=Side(style='thin'), right=Side(style='thin'),
        top=Side(style='thin'), bottom=Side(style='thin')
    )
    center_align = Alignment(horizontal='center', vertical='center')
    right_align = Alignment(horizontal='right', vertical='center')
    
    # 标题
    ws.merge_cells('A1:F1')
    ws['A1'] = "应收账款概览 - 未回款客户清单"
    ws['A1'].font = title_font
    ws['A1'].alignment = center_align
    
    ws.merge_cells('A2:F2')
    ws['A2'] = f"导出时间: {datetime.now().strftime('%Y-%m-%d %H:%M')} | 未回款总额: ¥{overdue_data['total_overdue']:,.2f}"
    ws['A2'].font = Font(name='微软雅黑', size=10, bold=True, color='C00000')
    ws['A2'].alignment = center_align
    
    # 表头
    headers = ['序号', '客户名称', '联系电话', '应收总额', '已回款额', '未回款余额']
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=4, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.border = thin_border
        cell.alignment = center_align
    
    # 数据行
    for idx, item in enumerate(overdue_data['customers'], 1):
        row = idx + 4
        values = [idx, item['customer_name'], item.get('phone', ''),
                  item['total_receivable'], item['total_payment'], item['balance']]
        
        for col, value in enumerate(values, 1):
            cell = ws.cell(row=row, column=col, value=value)
            cell.font = normal_font
            cell.border = thin_border
            if col in [4, 5, 6]:
                cell.alignment = right_align
                cell.number_format = '#,##0.00'
                if col == 6:
                    cell.font = Font(name='微软雅黑', size=10, bold=True, color='C00000')
            else:
                cell.alignment = center_align
    
    # 合计行
    total_row = len(overdue_data['customers']) + 5
    ws.merge_cells(f'A{total_row}:C{total_row}')
    ws.cell(row=total_row, column=1, value='合计').font = Font(name='微软雅黑', size=11, bold=True)
    ws.cell(row=total_row, column=1).alignment = center_align
    ws.cell(row=total_row, column=1).fill = total_fill
    
    total_recv = sum(c['total_receivable'] for c in overdue_data['customers'])
    total_pay = sum(c['total_payment'] for c in overdue_data['customers'])
    
    for col, val in [(4, total_recv), (5, total_pay), (6, overdue_data['total_overdue'])]:
        cell = ws.cell(row=total_row, column=col, value=val)
        cell.font = Font(name='微软雅黑', size=11, bold=True)
        cell.alignment = right_align
        cell.number_format = '#,##0.00'
        cell.fill = total_fill
        cell.border = thin_border
    
    # 列宽
    ws.column_dimensions['A'].width = 8
    ws.column_dimensions['B'].width = 22
    ws.column_dimensions['C'].width = 16
    ws.column_dimensions['D'].width = 16
    ws.column_dimensions['E'].width = 16
    ws.column_dimensions['F'].width = 18
    
    # 保存
    filename = f"应收账款概览_{datetime.now().strftime('%Y%m%d')}.xlsx"
    filepath = os.path.join(output_dir, filename)
    wb.save(filepath)
    return filepath, None


def export_all_records(db, output_dir=None):
    """导出所有收款回款记录"""
    if not HAS_OPENPYXL:
        return None, "需要安装openpyxl: pip install openpyxl"
    
    if output_dir is None:
        output_dir = os.path.dirname(os.path.abspath(__file__))
    
    wb = Workbook()
    
    # 样式
    header_font = Font(name='微软雅黑', size=11, bold=True, color='FFFFFF')
    normal_font = Font(name='微软雅黑', size=10)
    recv_fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
    pay_fill = PatternFill(start_color='548235', end_color='548235', fill_type='solid')
    thin_border = Border(
        left=Side(style='thin'), right=Side(style='thin'),
        top=Side(style='thin'), bottom=Side(style='thin')
    )
    center_align = Alignment(horizontal='center', vertical='center')
    right_align = Alignment(horizontal='right', vertical='center')
    
    # ===== 收款记录表 =====
    ws1 = wb.active
    ws1.title = "收款记录"
    
    ws1.merge_cells('A1:F1')
    ws1['A1'] = "收款记录（应收账款）"
    ws1['A1'].font = Font(name='微软雅黑', size=14, bold=True)
    ws1['A1'].alignment = center_align
    
    headers1 = ['序号', '客户名称', '金额', '发票号', '摘要', '到期日']
    for col, h in enumerate(headers1, 1):
        cell = ws1.cell(row=3, column=col, value=h)
        cell.font = header_font
        cell.fill = recv_fill
        cell.border = thin_border
        cell.alignment = center_align
    
    receivables = db.get_all_receivables()
    for idx, r in enumerate(receivables, 1):
        row = idx + 3
        vals = [idx, r['customer_name'], r['amount'], r.get('invoice_no', ''), 
                r.get('description', ''), r.get('due_date', '')]
        for col, v in enumerate(vals, 1):
            cell = ws1.cell(row=row, column=col, value=v)
            cell.font = normal_font
            cell.border = thin_border
            if col == 3:
                cell.alignment = right_align
                cell.number_format = '#,##0.00'
            else:
                cell.alignment = center_align
    
    ws1.column_dimensions['A'].width = 8
    ws1.column_dimensions['B'].width = 22
    ws1.column_dimensions['C'].width = 14
    ws1.column_dimensions['D'].width = 16
    ws1.column_dimensions['E'].width = 25
    ws1.column_dimensions['F'].width = 14
    
    # ===== 回款记录表 =====
    ws2 = wb.create_sheet("回款记录")
    
    ws2.merge_cells('A1:G1')
    ws2['A1'] = "回款记录"
    ws2['A1'].font = Font(name='微软雅黑', size=14, bold=True)
    ws2['A1'].alignment = center_align
    
    headers2 = ['序号', '客户名称', '金额', '回款日期', '回款方式', '收据号', '备注']
    for col, h in enumerate(headers2, 1):
        cell = ws2.cell(row=3, column=col, value=h)
        cell.font = header_font
        cell.fill = pay_fill
        cell.border = thin_border
        cell.alignment = center_align
    
    payments = db.get_all_payments()
    for idx, p in enumerate(payments, 1):
        row = idx + 3
        vals = [idx, p['customer_name'], p['amount'], p['payment_date'],
                p.get('payment_method', ''), p.get('receipt_no', ''), p.get('notes', '')]
        for col, v in enumerate(vals, 1):
            cell = ws2.cell(row=row, column=col, value=v)
            cell.font = normal_font
            cell.border = thin_border
            if col == 3:
                cell.alignment = right_align
                cell.number_format = '#,##0.00'
            else:
                cell.alignment = center_align
    
    ws2.column_dimensions['A'].width = 8
    ws2.column_dimensions['B'].width = 22
    ws2.column_dimensions['C'].width = 14
    ws2.column_dimensions['D'].width = 14
    ws2.column_dimensions['E'].width = 14
    ws2.column_dimensions['F'].width = 16
    ws2.column_dimensions['G'].width = 20
    
    # 保存
    filename = f"收款回款全部记录_{datetime.now().strftime('%Y%m%d')}.xlsx"
    filepath = os.path.join(output_dir, filename)
    wb.save(filepath)
    return filepath, None
