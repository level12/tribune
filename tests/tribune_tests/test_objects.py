from io import BytesIO
import operator
from unittest import mock

from blazeutils.datastructures import BlankObject
from blazeutils.spreadsheets import xlsx_to_strio
import openpyxl
import pytest
import wrapt
from xlsxwriter import Workbook

from tribune import (
    LabeledColumn,
    PortraitRow,
    ProgrammingError,
    ReportSheet,
    SheetColumn,
    SheetSection,
    SheetUnit,
)

from .entities import Person
from .reports import CarDealerSheet, CarSheet
from .utils import find_sheet_col, find_sheet_row


class OpenpyxlSheet:
    def __init__(self, sheet):
        self.sheet = sheet

    def cell_value(self, row, column):
        return self.sheet.cell(row + 1, column + 1).value or ''


def openpyxl_sheet(workbook, name):
    book = openpyxl.load_workbook(xlsx_to_strio(workbook), data_only=True)
    return OpenpyxlSheet(book[name])


def car_data(self):
    return [
        {
            'year': 1998,
            'make': 'Ford',
            'model': 'Taurus',
            'style': 'SE Wagon',
            'color': 'silver',
            'book_value': 1500,
        },
        {
            'year': 2004,
            'make': 'Oldsmobile',
            'model': 'Alero',
            'style': '4D Sedan',
            'color': 'silver',
            'book_value': 4500,
        },
        {
            'year': 2003,
            'make': 'Ford',
            'model': 'F-150',
            'style': 'XL Supercab',
            'color': 'blue',
            'book_value': 8500,
        },
    ]


def dealer_data(self):
    return [
        {
            'sale_count': 5,
            'sale_income': 75000,
            'sale_expense': 25000,
            'rental_count': 46,
            'rental_income': 8600,
            'rental_expense': 2900,
            'lease_count': 27,
            'lease_income': 10548,
            'lease_expense': 3680,
            'total_net': 100000,
        },
    ]


class TestSheetDecl:
    @mock.patch('tribune_tests.reports.CarSheet.fetch_records', car_data)
    def test_sheet_units(self):
        sheet = CarSheet(Workbook(BytesIO()))
        assert len(sheet.units) == 4

    @mock.patch('tribune_tests.reports.CarSheet.fetch_records', car_data)
    def test_section_units(self):
        sheet = CarSheet(Workbook(BytesIO()))
        section = sheet.units[1]
        assert len(section.units) == 3

    @mock.patch('tribune_tests.reports.CarSheet.fetch_records', car_data)
    def test_attribute_values_passed_to_section_instance(self):
        sheet = CarSheet(Workbook(BytesIO()))
        car_model_section = sheet.units[1]
        assert car_model_section.foo == 'bar'

    @mock.patch('tribune_tests.reports.CarSheet.fetch_records', car_data)
    def test_attribute_values_passed_to_column_instance(self):
        sheet = CarSheet(Workbook(BytesIO()))
        car_model_section = sheet.units[1]
        car_year_column = car_model_section.units[0]
        assert car_year_column.xls_width == 15

    @mock.patch('tribune_tests.reports.CarSheet.fetch_records')
    def test_filter_args(self, m_fetch):
        CarSheet(Workbook(BytesIO()), filter_arg_a='foo', filter_arg_b='bar')
        m_fetch.assert_called_once_with(arg_a='foo', arg_b='bar')

    def test_deep_copy_sqlalchemy(self):
        """SQLALchemy objects like InstrumentedAttribute do not like deep copies. In the cases used
        by tribune, anything inheriting QueryableAttribute is treated differently, simply assigning
        the value over on the copy (instead of copying and then copying all underlying objects)."""
        base_row = PortraitRow('foo', Person.firstname)
        base_row.new_instance(None)

    def test_deep_copy_sqlalchemy_tuple(self):
        """
        tribune supports tuple expressions as values (formulated as as a 3-tuple,
        `(value1, value2, operator)`). As the tuple-values could be QueryableAttributes,
        we don't necessarily want to deep-copy

        :return:
        """
        base_row = PortraitRow('foo', (Person.intcol, -1, operator.mul))
        base_row.new_instance(None)

        base_row = PortraitRow('foo', (-1, Person.intcol, operator.mul))
        base_row.new_instance(None)

        base_row = PortraitRow('foo', ((Person.intcol, -1, operator.mul), -1, operator.mul))
        base_row.new_instance(None)

    def test_deep_copy_unbound_method(self):
        """This test is kind of hard to set up, so it needs some explanation. A great deal of
        function objects are fine with the deep copy, but this particular case is not. What we
        have is an unbound method (status_render) wrapped in a decorator."""

        def status_render(row):
            pass

        @wrapt.decorator
        def some_decorator(wrapped, instance, args, kwargs):
            (row,) = args
            return wrapped(row)

        class DummyUnit(SheetUnit):
            def __init__(self):
                self.foo = some_decorator(status_render)

        base_unit = DummyUnit()
        base_unit.new_instance(None)

    def test_deep_copy_static_method(self):
        """This test is kind of hard to set up, so it needs some explanation. A great deal of
        function objects are fine with the deep copy, but this particular case is not. What we
        have is an static method (status_render) wrapped in a decorator."""

        @wrapt.decorator
        def some_decorator(wrapped, instance, args, kwargs):
            (row,) = args
            return wrapped(row)

        class DummyUnit(SheetUnit):
            @staticmethod
            def status_render(row):
                pass

            def __init__(self):
                self.foo = some_decorator(self.status_render)

        base_unit = DummyUnit()
        base_unit.new_instance(None)


class TestSheetColumn:
    def test_extract_data_no_key(self):
        col = SheetColumn()
        assert col.extract_data({}) == ''

    def test_extract_data_attr(self):
        col = SheetColumn('bar')
        assert (
            col.extract_data(
                BlankObject(
                    foo=1,
                    bar='something',
                    baz='else',
                ),
            )
            == 'something'
        )

    def test_extract_data_dict(self):
        col = SheetColumn('bar')
        assert col.extract_data({'foo': 1, 'bar': 'something', 'baz': 'else'}) == 'something'

    def test_extract_data_string(self):
        col = SheetColumn('bar')
        assert col.extract_data({'foo': 1, 'baz': 'else'}) == 'bar'

    def test_extract_data_sacol(self):
        person = Person.testing_create()
        col = SheetColumn(Person.firstname)
        assert col.extract_data(person) == person.firstname

    def test_extract_data_sacol_altcolname(self):
        person = Person.testing_create(lastname='foo')
        col = SheetColumn(Person.lastname)
        assert col.extract_data(person) == 'foo'

    def test_extract_data_combined_sacol(self):
        person = Person.testing_create(intcol=8, floatcol=9)
        col = SheetColumn((Person.intcol, Person.floatcol, operator.add))
        assert col.extract_data(person) == 17

    def test_extract_data_combined_string(self):
        col = SheetColumn(('foo', 'bar', operator.add))
        assert col.extract_data({'foo': 9, 'bar': 8}) == 17

    def test_extract_data_combined_int(self):
        col = SheetColumn((9, 8, operator.add))
        assert col.extract_data({}) == 17

    def test_extract_data_combined_float(self):
        col = SheetColumn((9.5, 8, operator.add))
        assert col.extract_data({}) == 17.5

    def test_header_construction(self):
        class TestSheet(ReportSheet):
            def fetch_records(self):
                return []

            pre_data_rows = 5
            SheetColumn('key', header_2='foo', header_4='bar')

        sheet = TestSheet(Workbook(BytesIO()))
        col = sheet.units[0]
        assert col.header_data == ['', '', 'foo', '', 'bar']

    def test_header_construction_overflows_sheet(self):
        class TestSheet(ReportSheet):
            def fetch_records(self):
                return []

            pre_data_rows = 3
            SheetColumn('key', header_2='foo', header_4='bar')

        with pytest.raises(ProgrammingError) as exc_info:
            TestSheet(Workbook(BytesIO()))
        assert 'not enough pre-data rows on sheet' in str(exc_info)

    def test_width(self):
        col = SheetColumn('key')
        col.register_col_width('something')
        col.register_col_width('something else')
        assert col.xls_computed_width == 14


class TestLabeledColumn:
    def test_header_construction(self):
        col = LabeledColumn('foo\nbar', 'key')
        assert col._init_header == {0: 'foo', 1: 'bar'}

    def test_header_construction_offset(self):
        class _LabeledColumn(LabeledColumn):
            header_start_row = 4

        col = _LabeledColumn('foo\nbar', 'key')
        assert col._init_header == {4: 'foo', 5: 'bar'}


class TestOutput:
    @mock.patch('tribune_tests.reports.CarSheet.fetch_records', car_data)
    def test_to_bytes_exports_the_whole_workbook(self):
        workbook = Workbook()
        report = CarSheet(workbook)
        workbook.add_worksheet('Notes').write('A1', 'Inventory')

        data = report.to_bytes()

        assert isinstance(data, bytes)
        book = openpyxl.load_workbook(BytesIO(data), data_only=True)
        assert book['Car Info']['A1'].value == 'Cars'
        assert book['Car Info']['B5'].value == 1998
        assert book['Notes']['A1'].value == 'Inventory'

    @mock.patch('tribune_tests.reports.CarSheet.fetch_records', car_data)
    def test_to_bytes_rejects_a_closed_workbook(self):
        report = CarSheet(Workbook(BytesIO()))
        report.parent_book.close()

        with pytest.raises(ValueError, match='closed'):
            report.to_bytes()

    @mock.patch('tribune_tests.reports.CarSheet.fetch_records', car_data)
    def generate_report(self, reportcls=CarSheet):
        wb = Workbook(BytesIO())
        ws = wb.add_worksheet(reportcls.sheet_name)
        reportcls(wb, worksheet=ws)
        return openpyxl_sheet(wb, 'Car Info')

    def test_header(self):
        ws = self.generate_report()
        assert ws.cell_value(0, 0) == 'Cars'

    @pytest.mark.parametrize(
        'row,column,value',
        [
            (2, 0, ''),
            (2, 1, 'Year'),
            (2, 2, 'Make'),
            (2, 3, 'Model'),
            (2, 4, 'Style'),
            (2, 5, 'Color'),
            (2, 6, 'Blue'),
            (3, 6, 'Book'),
        ],
    )
    def test_column_headings(self, row, column, value):
        ws = self.generate_report()
        assert ws.cell_value(row, column) == value

    @pytest.mark.parametrize('data_row, data', list(enumerate(car_data(None))))
    @pytest.mark.parametrize(
        'header,key',
        [
            ('Year', 'year'),
            ('Make', 'make'),
            ('Model', 'model'),
            ('Style', 'style'),
            ('Color', 'color'),
            ('Blue', 'book_value'),
        ],
    )
    def test_column_data(self, header, key, data_row, data):
        ws = self.generate_report()
        row = data_row + 4
        col = header if isinstance(header, int) else find_sheet_col(ws, header, 2)
        assert ws.cell_value(row, 0) == ''
        assert ws.cell_value(row, col) == data[key]

    def test_merged_section_heading(self):
        class TestSheet(ReportSheet):
            class CarMergedHeaderSection(SheetSection):
                LabeledColumn('Style', 'style')
                LabeledColumn('Color', 'color')

                def write_header(self):
                    record_dict = {'foo': 'bar', 'baz': 'data'}
                    self.sheet.write_simple_merge(2, (record_dict, 'baz'))

            pre_data_rows = 1
            sheet_name = 'Car Info'
            CarMergedHeaderSection()

            def fetch_records(self):
                return []

        ws = self.generate_report(reportcls=TestSheet)
        assert ws.cell_value(0, 0) == 'data'

    def test_merged_section_heading_single_length(self):
        class TestSheet(ReportSheet):
            class CarMergedHeaderSection(SheetSection):
                LabeledColumn('Style', 'style')

                def write_header(self):
                    record_dict = {'foo': 'bar', 'baz': 'data'}
                    self.sheet.write_simple_merge(1, (record_dict, 'baz'))

            pre_data_rows = 1
            sheet_name = 'Car Info'
            CarMergedHeaderSection()

            def fetch_records(self):
                return []

        ws = self.generate_report(reportcls=TestSheet)
        assert ws.cell_value(0, 0) == 'data'


class TestPortraitOutput:
    @mock.patch('tribune_tests.reports.CarDealerSheet.fetch_records', dealer_data)
    def generate_report(self):
        wb = Workbook(BytesIO())
        ws = wb.add_worksheet(CarDealerSheet.sheet_name)
        CarDealerSheet(wb, worksheet=ws)
        return openpyxl_sheet(wb, 'Dealership Summary')

    def test_header(self):
        ws = self.generate_report()
        assert ws.cell_value(0, 0) == 'Dealership'

    @pytest.mark.parametrize(
        'row,column,value',
        [
            (3, 0, ''),
            (3, 1, 'Count'),
            (3, 2, 'Income'),
            (3, 3, 'Expense'),
            (3, 4, 'Net'),
        ],
    )
    def test_column_headings(self, row, column, value):
        ws = self.generate_report()
        assert ws.cell_value(row, column) == value

    @pytest.mark.parametrize(
        'row_header,column,value',
        [
            ('Sales', 1, 5),
            ('Sales', 2, 75000),
            ('Sales', 3, 25000),
            ('Sales', 4, 50000),
            ('Rentals', 1, 46),
            ('Rentals', 2, 8600),
            ('Rentals', 3, 2900),
            ('Rentals', 4, 5700),
            ('Leases', 1, 27),
            ('Leases', 2, 10548),
            ('Leases', 3, 3680),
            ('Leases', 4, 6868),
            ('Totals', 4, 100000),
        ],
    )
    def test_row_data(self, row_header, column, value):
        ws = self.generate_report()
        row = find_sheet_row(ws, row_header, 0)
        assert ws.cell_value(row, column) == value
