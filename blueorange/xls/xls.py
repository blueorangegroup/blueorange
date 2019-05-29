# -*- coding: utf-8 -*-

import xlwt
import io
import base64
from six import string_types


class XlsBuilder:
    def __init__(self, sheet_name, styles={}):
        """
        Inicializa el builder para su uso
        :param sheet_name: nombre de la hoja del libro
        :param styles: diccionario de estilos a utilizar en el libro (nombre y especificacion)
        """
        self.book = xlwt.Workbook(encoding='utf-8')
        self.sheet = self.book.add_sheet(sheet_name)
        self.styles = {}
        for style_name, style_detail in styles.items():
            if len(style_detail) == 1:
                self.styles[style_name] = xlwt.easyxf(style_detail[0])
            else:
                self.styles[style_name] = xlwt.easyxf(style_detail[0], num_format_str=style_detail[1])

    def set_col_visibility(self, col, visible):
        self.sheet.col(col - 1).hidden = int(not visible)

    def write_cell(self, row, col, data, style):
        """
        Escribe una celda en el archivo
        :param row: numero de fila de la celda a escribir (la primera es la 1)
        :param col: numero de columna de la celda a escribir (la primera es la 1)
        :param data: dato a escribir (si empieza con = se lo analiza como formula)
        :param style: estilo a utilizar
        """
        self.sheet.write(row - 1, col - 1,
                         xlwt.Formula(data[1:]) if isinstance(data, string_types) and data.startswith('=') else data,
                         self.styles.get(style))

    def write_row(self, row, data, styles):
        """
        Escribe una fila entera comenzando por la primera columna
        :param row: numero de la fila a escribir (la primera es la 1)
        :param data: iterable de datos que se escribiran
        :param styles: estilos a utilizar (1 para toda la fila o 1 para cada celda)
        """
        for i in xrange(len(data)):
            self.write_cell(row, i + 1, data[i], styles[0] if len(styles) == 1 else styles[i])

    def get_file(self):
        """
        Genera el archivo con los datos agregados hasta el momento
        :return: archivo encodeado
        """
        file_data = io.BytesIO()
        self.book.save(file_data)
        file = base64.b64encode(file_data.getvalue())
        return file

