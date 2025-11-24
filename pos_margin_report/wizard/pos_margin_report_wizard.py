# -*- coding: utf-8 -*-
from odoo import models, fields, api
from odoo.exceptions import UserError
import io
import base64
from datetime import datetime


class PosMarginReportWizard(models.TransientModel):
    _name = 'pos.margin.report.wizard'
    _description = 'POS Margin Report Wizard'

    date_from = fields.Datetime(
        string='From Date & Time',
        required=True,
        default=lambda self: fields.Datetime.now().replace(hour=0, minute=0, second=0)
    )
    date_to = fields.Datetime(
        string='To Date & Time',
        required=True,
        default=lambda self: fields.Datetime.now().replace(hour=23, minute=59, second=59)
    )
    warehouse_ids = fields.Many2many(
        'stock.warehouse',
        string='Warehouses',
        help='Leave empty to include all warehouses'
    )
    company_id = fields.Many2one(
        'res.company',
        string='Company',
        default=lambda self: self.env.company
    )
    excel_file = fields.Binary(
        string='Excel File',
        readonly=True
    )
    excel_filename = fields.Char(
        string='Filename',
        readonly=True
    )

    def action_generate_excel_report(self):
        """Generate Excel report with margin analysis"""
        self.ensure_one()
        
        if self.date_from > self.date_to:
            raise UserError('Start date must be before end date.')
        
        # Import here to handle missing dependency gracefully
        try:
            import xlsxwriter
        except ImportError:
            raise UserError(
                'The Python library "xlsxwriter" is required to generate Excel reports.\n'
                'Please install it with: pip install xlsxwriter'
            )
        
        # Generate the Excel file
        from odoo.addons.pos_margin_report.report.pos_margin_excel_report import PosMarginExcelReport
        
        excel_report = PosMarginExcelReport(self)
        file_data = excel_report.generate_report()
        
        # Save to wizard
        filename = f'POS_Margin_Report_{self.date_from.strftime("%Y%m%d_%H%M")}_{self.date_to.strftime("%Y%m%d_%H%M")}.xlsx'
        self.write({
            'excel_file': base64.b64encode(file_data),
            'excel_filename': filename,
        })
        
        # Return action to download
        return {
            'type': 'ir.actions.act_url',
            'url': f'/web/content?model=pos.margin.report.wizard&id={self.id}&field=excel_file&filename={filename}&download=true',
            'target': 'self',
        }
