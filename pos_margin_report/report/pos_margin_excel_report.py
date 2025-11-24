# -*- coding: utf-8 -*-
import io
from datetime import datetime
try:
    import xlsxwriter
except ImportError:
    xlsxwriter = None


class PosMarginExcelReport:
    """Generate beautiful Excel report for POS Margin Analysis"""
    
    def __init__(self, wizard):
        self.wizard = wizard
        self.env = wizard.env
        
    def generate_report(self):
        """Main method to generate the Excel report"""
        output = io.BytesIO()
        workbook = xlsxwriter.Workbook(output, {'in_memory': True})
        
        # Get data grouped by warehouse
        warehouse_data = self._get_warehouse_data()
        
        # Create summary sheet first
        self._create_summary_sheet(workbook, warehouse_data)
        
        # Create product detail sheet
        self._create_product_detail_sheet(workbook, warehouse_data)
        
        # Create a sheet for each warehouse
        for warehouse_name, orders in warehouse_data.items():
            self._create_warehouse_sheet(workbook, warehouse_name, orders)
        
        workbook.close()
        output.seek(0)
        return output.read()
    
    def _get_warehouse_data(self):
        """Fetch POS orders grouped by warehouse"""
        domain = [
            ('date_order', '>=', self.wizard.date_from),
            ('date_order', '<=', self.wizard.date_to),
            ('state', 'in', ['paid', 'done', 'invoiced']),
        ]
        
        if self.wizard.warehouse_ids:
            domain.append(('config_id.warehouse_id', 'in', self.wizard.warehouse_ids.ids))
        
        orders = self.env['pos.order'].search(domain, order='date_order')
        
        # Group by warehouse
        warehouse_orders = {}
        for order in orders:
            warehouse = order.config_id.warehouse_id
            warehouse_name = warehouse.name if warehouse else 'Undefined Warehouse'
            
            if warehouse_name not in warehouse_orders:
                warehouse_orders[warehouse_name] = []
            
            warehouse_orders[warehouse_name].append(order)
        
        return warehouse_orders
    
    def _calculate_order_margin(self, order):
        """Calculate margin for a single order"""
        cost = 0.0
        for line in order.lines:
            if line.product_id:
                cost += (line.product_id.standard_price or 0.0) * (line.qty or 0.0)
        
        revenue = order.amount_total or 0.0
        margin = revenue - cost
        margin_percent = (margin / revenue * 100) if revenue else 0.0
        
        return {
            'revenue': revenue,
            'cost': cost,
            'margin': margin,
            'margin_percent': margin_percent
        }
    
    def _create_product_detail_sheet(self, workbook, warehouse_data):
        """Create a detailed sheet showing all products sold"""
        worksheet = workbook.add_worksheet('Product Details')
        formats = self._get_formats(workbook)
        
        # Header
        row = 0
        worksheet.merge_range(row, 0, row, 7, 'Product Sales Detail', formats['title'])
        row += 1
        worksheet.merge_range(row, 0, row, 7, 
                            f"Period: {self.wizard.date_from.strftime('%Y-%m-%d %H:%M')} to {self.wizard.date_to.strftime('%Y-%m-%d %H:%M')}", 
                            formats['subtitle'])
        row += 2
        
        # Column headers
        headers = ['Product Name', 'Warehouse', 'Qty Sold', 'Unit Cost', 'Total Cost', 'Revenue', 'Margin', 'Margin %']
        for col, header in enumerate(headers):
            worksheet.write(row, col, header, formats['header'])
        
        row += 1
        
        # Collect all product sales
        product_sales = {}
        
        for warehouse_name, orders in warehouse_data.items():
            for order in orders:
                for line in order.lines:
                    if not line.product_id:
                        continue
                    
                    key = (line.product_id.id, warehouse_name)
                    
                    if key not in product_sales:
                        product_sales[key] = {
                            'product_name': line.product_id.name,
                            'warehouse': warehouse_name,
                            'qty': 0.0,
                            'cost': 0.0,
                            'revenue': 0.0,
                        }
                    
                    unit_cost = line.product_id.standard_price or 0.0
                    qty = line.qty or 0.0
                    revenue = line.price_subtotal_incl or 0.0
                    
                    product_sales[key]['qty'] += qty
                    product_sales[key]['cost'] += unit_cost * qty
                    product_sales[key]['revenue'] += revenue
        
        # Sort by product name
        sorted_products = sorted(product_sales.items(), key=lambda x: (x[1]['warehouse'], x[1]['product_name']))
        
        # Totals
        total_qty = 0
        total_cost = 0
        total_revenue = 0
        total_margin = 0
        
        # Write product data
        for key, data in sorted_products:
            margin = data['revenue'] - data['cost']
            margin_percent = (margin / data['revenue'] * 100) if data['revenue'] else 0
            unit_cost = (data['cost'] / data['qty']) if data['qty'] else 0
            
            worksheet.write(row, 0, data['product_name'], formats['cell'])
            worksheet.write(row, 1, data['warehouse'], formats['cell'])
            worksheet.write(row, 2, data['qty'], formats['number'])
            worksheet.write(row, 3, unit_cost, formats['currency'])
            worksheet.write(row, 4, data['cost'], formats['currency'])
            worksheet.write(row, 5, data['revenue'], formats['currency'])
            worksheet.write(row, 6, margin, formats['currency'])
            worksheet.write(row, 7, margin_percent, formats['percentage'])
            
            total_qty += data['qty']
            total_cost += data['cost']
            total_revenue += data['revenue']
            total_margin += margin
            
            row += 1
        
        # Total row
        total_margin_percent = (total_margin / total_revenue * 100) if total_revenue else 0
        
        worksheet.write(row, 0, 'TOTAL', formats['total'])
        worksheet.write(row, 1, '', formats['total'])
        worksheet.write(row, 2, total_qty, formats['total_number'])
        worksheet.write(row, 3, '', formats['total'])
        worksheet.write(row, 4, total_cost, formats['total_currency'])
        worksheet.write(row, 5, total_revenue, formats['total_currency'])
        worksheet.write(row, 6, total_margin, formats['total_currency'])
        worksheet.write(row, 7, total_margin_percent, formats['total_percentage'])
        
        # Set column widths
        worksheet.set_column('A:A', 40)
        worksheet.set_column('B:B', 25)
        worksheet.set_column('C:C', 12)
        worksheet.set_column('D:G', 15)
        worksheet.set_column('H:H', 12)
        
        # Freeze panes
        worksheet.freeze_panes(4, 0)
    
    def _create_warehouse_sheet(self, workbook, warehouse_name, orders):
        """Create a detailed sheet for one warehouse"""
        worksheet = workbook.add_worksheet(warehouse_name[:31])
        formats = self._get_formats(workbook)
        
        # Write header
        row = 0
        worksheet.merge_range(row, 0, row, 8, f'POS Margin Report - {warehouse_name}', formats['title'])
        row += 1
        worksheet.merge_range(row, 0, row, 8, 
                            f"Period: {self.wizard.date_from.strftime('%Y-%m-%d %H:%M')} to {self.wizard.date_to.strftime('%Y-%m-%d %H:%M')}", 
                            formats['subtitle'])
        row += 2
        
        # Column headers
        headers = ['Date', 'Order Ref', 'Product', 'Qty', 'Customer', 'Revenue', 'Cost', 'Margin', 'Margin %']
        for col, header in enumerate(headers):
            worksheet.write(row, col, header, formats['header'])
        
        row += 1
        
        # Data rows
        total_qty = 0
        total_revenue = 0
        total_cost = 0
        total_margin = 0
        
        for order in orders:
            for line in order.lines:
                if not line.product_id:
                    continue
                
                unit_cost = line.product_id.standard_price or 0.0
                qty = line.qty or 0.0
                line_cost = unit_cost * qty
                line_revenue = line.price_subtotal_incl or 0.0
                line_margin = line_revenue - line_cost
                line_margin_percent = (line_margin / line_revenue * 100) if line_revenue else 0
                
                worksheet.write(row, 0, order.date_order.strftime('%Y-%m-%d %H:%M'), formats['cell'])
                worksheet.write(row, 1, order.name, formats['cell'])
                worksheet.write(row, 2, line.product_id.name, formats['cell'])
                worksheet.write(row, 3, qty, formats['number'])
                worksheet.write(row, 4, order.partner_id.name or 'Walk-in Customer', formats['cell'])
                worksheet.write(row, 5, line_revenue, formats['currency'])
                worksheet.write(row, 6, line_cost, formats['currency'])
                worksheet.write(row, 7, line_margin, formats['currency'])
                worksheet.write(row, 8, line_margin_percent, formats['percentage'])
                
                total_qty += qty
                total_revenue += line_revenue
                total_cost += line_cost
                total_margin += line_margin
                
                row += 1
        
        # Total row
        total_margin_percent = (total_margin / total_revenue * 100) if total_revenue else 0
        
        worksheet.write(row, 0, 'TOTAL', formats['total'])
        worksheet.write(row, 1, '', formats['total'])
        worksheet.write(row, 2, '', formats['total'])
        worksheet.write(row, 3, total_qty, formats['total_number'])
        worksheet.write(row, 4, '', formats['total'])
        worksheet.write(row, 5, total_revenue, formats['total_currency'])
        worksheet.write(row, 6, total_cost, formats['total_currency'])
        worksheet.write(row, 7, total_margin, formats['total_currency'])
        worksheet.write(row, 8, total_margin_percent, formats['total_percentage'])
        
        # Set column widths
        worksheet.set_column('A:A', 18)
        worksheet.set_column('B:B', 18)
        worksheet.set_column('C:C', 35)
        worksheet.set_column('D:D', 10)
        worksheet.set_column('E:E', 25)
        worksheet.set_column('F:H', 15)
        worksheet.set_column('I:I', 12)
        
        # Freeze panes
        worksheet.freeze_panes(4, 0)
    
    def _create_summary_sheet(self, workbook, warehouse_data):
        """Create a summary sheet with totals per warehouse"""
        worksheet = workbook.add_worksheet('Summary')
        formats = self._get_formats(workbook)
        
        # Header
        row = 0
        worksheet.merge_range(row, 0, row, 4, 'POS Margin Report - Summary', formats['title'])
        row += 1
        worksheet.merge_range(row, 0, row, 4, 
                            f"Period: {self.wizard.date_from.strftime('%Y-%m-%d %H:%M')} to {self.wizard.date_to.strftime('%Y-%m-%d %H:%M')}", 
                            formats['subtitle'])
        row += 2
        
        # Column headers
        headers = ['Warehouse', 'Revenue', 'Cost', 'Margin', 'Margin %']
        for col, header in enumerate(headers):
            worksheet.write(row, col, header, formats['header'])
        
        row += 1
        
        # Summary data
        grand_revenue = 0
        grand_cost = 0
        grand_margin = 0
        
        for warehouse_name, orders in warehouse_data.items():
            warehouse_revenue = 0
            warehouse_cost = 0
            
            for order in orders:
                margin_data = self._calculate_order_margin(order)
                warehouse_revenue += margin_data['revenue']
                warehouse_cost += margin_data['cost']
            
            warehouse_margin = warehouse_revenue - warehouse_cost
            warehouse_margin_percent = (warehouse_margin / warehouse_revenue * 100) if warehouse_revenue else 0
            
            worksheet.write(row, 0, warehouse_name, formats['cell'])
            worksheet.write(row, 1, warehouse_revenue, formats['currency'])
            worksheet.write(row, 2, warehouse_cost, formats['currency'])
            worksheet.write(row, 3, warehouse_margin, formats['currency'])
            worksheet.write(row, 4, warehouse_margin_percent, formats['percentage'])
            
            grand_revenue += warehouse_revenue
            grand_cost += warehouse_cost
            grand_margin += warehouse_margin
            
            row += 1
        
        # Grand total
        grand_margin_percent = (grand_margin / grand_revenue * 100) if grand_revenue else 0
        
        worksheet.write(row, 0, 'GRAND TOTAL', formats['total'])
        worksheet.write(row, 1, grand_revenue, formats['total_currency'])
        worksheet.write(row, 2, grand_cost, formats['total_currency'])
        worksheet.write(row, 3, grand_margin, formats['total_currency'])
        worksheet.write(row, 4, grand_margin_percent, formats['total_percentage'])
        
        # Set column widths
        worksheet.set_column('A:A', 30)
        worksheet.set_column('B:D', 15)
        worksheet.set_column('E:E', 12)
    
    def _get_formats(self, workbook):
        """Define Excel cell formats"""
        return {
            'title': workbook.add_format({
                'bold': True,
                'font_size': 16,
                'align': 'center',
                'valign': 'vcenter',
                'fg_color': '#4472C4',
                'font_color': 'white',
                'border': 1
            }),
            'subtitle': workbook.add_format({
                'font_size': 11,
                'align': 'center',
                'valign': 'vcenter',
                'fg_color': '#D9E1F2',
                'border': 1
            }),
            'header': workbook.add_format({
                'bold': True,
                'font_size': 11,
                'align': 'center',
                'valign': 'vcenter',
                'fg_color': '#8EA9DB',
                'font_color': 'white',
                'border': 1
            }),
            'cell': workbook.add_format({
                'align': 'left',
                'valign': 'vcenter',
                'border': 1
            }),
            'number': workbook.add_format({
                'num_format': '#,##0.00',
                'align': 'right',
                'border': 1
            }),
            'currency': workbook.add_format({
                'num_format': '#,##0.00',
                'align': 'right',
                'border': 1
            }),
            'percentage': workbook.add_format({
                'num_format': '0.00"%"',
                'align': 'right',
                'border': 1
            }),
            'total': workbook.add_format({
                'bold': True,
                'fg_color': '#FFC000',
                'border': 1
            }),
            'total_number': workbook.add_format({
                'bold': True,
                'num_format': '#,##0.00',
                'align': 'right',
                'fg_color': '#FFC000',
                'border': 1
            }),
            'total_currency': workbook.add_format({
                'bold': True,
                'num_format': '#,##0.00',
                'align': 'right',
                'fg_color': '#FFC000',
                'border': 1
            }),
            'total_percentage': workbook.add_format({
                'bold': True,
                'num_format': '0.00"%"',
                'align': 'right',
                'fg_color': '#FFC000',
                'border': 1
            }),
        }
