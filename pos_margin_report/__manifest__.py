# -*- coding: utf-8 -*-
{
    'name': "PoS Sales Margin Report",
    'summary': """
        Generates an Excel report showing sales margin per item, total margin,
        and the top 5 performing products.
    """,
    'description': """
        This module adds a new report under Point of Sale -> Reporting
        that allows users to generate a detailed sales margin report for a
        given date range and PoS configuration.
    """,
    'author': "Justin Msengi",
    'category': 'Point of Sale/Reporting',
    'version': '18.0.1.0.0',
    'website': 'https://github.com/GoldenJustin',
    'license': 'LGPL-3',
    'depends': [
        'base',
        'point_of_sale',
        'stock',
    ],
    'data': [
        'security/ir.model.access.csv',
        'wizard/pos_margin_report_wizard_views.xml',
    ],
    'external_dependencies': {
        'python': ['xlsxwriter'],
    },
    'installable': True,
    'application': False,
    'auto_install': False,
}
