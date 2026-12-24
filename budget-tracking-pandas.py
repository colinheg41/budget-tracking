#!/usr/bin/env python3
import pandas as pd
from datetime import datetime
from datetime import timedelta
from enum import Enum
from pathlib import Path
from typing import Any, cast
from odf.opendocument import load
from odf.table import Table, TableCell, TableRow
from odf.style import Style, TextProperties, Map
from odf.number import (CurrencyStyle, DateStyle, Number,
                        CurrencySymbol, Day, Month, Year, Text as DText)
import time
import traceback
import pyperclip

date_format = '%Y-%m-%d'
start_date = datetime.strptime('2026-06-14', date_format)
end_date = datetime.strptime('2028-02-01', date_format)

expenses_file = 'expenses.ods'
recurring_expenses_sheet = 'recurring_expenses'
recurring_expense_adjustments_sheet = 'recurring_expense_adjustments'
one_time_expenses_sheet = 'one_time_expenses'
balances_sheet = 'balances'
results_sheet = 'results'

class ExpenseType(Enum):
    text: str

    SET_BALANCE = (1, "Set balance")
    ONE_TIME = (2, "One-time")
    RECURRING = (3, "Recurring")
    ADJUSTED_RECURRING = (4, "Adjusted recurring")
    DEFAULT = (5, "Default")
    def __new__(cls, rank, text):
        item = object.__new__(cls); item._value_, item.text = rank, text; return item
    def __str__(self): return self.text
    def __lt__(self, other): return self.value < other.value if self.__class__ is other.__class__ else NotImplemented

class ExpenseRow:
    def __init__(self, name: str = '', date: str = '', amount: float = 999999999,
                 type: ExpenseType = ExpenseType.DEFAULT, delta: float | None = None,
                 notes: str = '', credit_card = '') -> None:
        self.name: str = name
        self.date: str = str(date)[:10]
        self.amount: float = amount
        self.balance: float = 99999999
        self.type: ExpenseType = type
        self.delta: float | None = delta
        self.notes: str = notes
        self.credit_card: str = credit_card

    def datetime_date(self):
        return datetime.strptime(self.date, date_format)

    def pandas_date(self):
        return pd.Timestamp(self.date)

    def __lt__(self, other):
        if self.date != other.date:
            return self.date < other.date
        return self.type > other.type

    def __repr__(self) -> str:
        return '\t'.join([str(x) for x in [self.date, self.name, self.amount, self.balance, self.type, self.delta]])

def add_months(date, months):
    date_str = date.strftime(date_format)
    date_list = date_str.split('-')
    date_list = [int(x) for x in date_list]
    date_list[1] += months
    while date_list[1] > 12:
        date_list[0] += 1
        date_list[1] -= 12
    date_list = [str(x) for x in date_list]
    return datetime.strptime('-'.join(date_list), date_format)

def save_df_to_ods(df, filepath, sheet_name):
    filepath = Path(filepath)
    # odfpy sets .spreadsheet dynamically in load(), so type checkers can't see it
    doc = cast(Any, load(filepath))

    # Remove existing sheet with same name, if present
    for table in doc.spreadsheet.getElementsByType(Table):
        # print(table.getAttribute("name"))
        if table.getAttribute("name") == sheet_name:
            # print('found')
            doc.spreadsheet.removeChild(table)

    # Write df to its own ods, then graft that sheet into the original doc
    tmp = filepath.with_suffix(".tmp.ods")
    with pd.ExcelWriter(tmp, engine="odf") as writer:
        df.to_excel(writer, sheet_name=sheet_name, index=False)

    new_doc = cast(Any, load(tmp))
    new_table = new_doc.spreadsheet.getElementsByType(Table)[0]
    new_table.setAttribute("name", sheet_name)

    # --- date data style (YYYY-MM-DD) ---
    date_ns = DateStyle(name="N-Date")
    date_ns.addElement(Month(style="long")); date_ns.addElement(DText(text="/"))
    date_ns.addElement(Day(style="long")); date_ns.addElement(DText(text="/"))
    date_ns.addElement(Year(style="long"))
    doc.styles.addElement(date_ns)

    # --- currency data style ($#,##0.00) ---
    cur_ns = CurrencyStyle(name="N-Currency")
    cur_ns.addElement(CurrencySymbol(language="en", country="US", text="$"))
    cur_ns.addElement(Number(decimalplaces="2", minintegerdigits="1", grouping="true"))
    # --- negative currency style (red) ---
    cur_neg = CurrencyStyle(name="N-Currency-Neg")
    cur_neg.addElement(TextProperties(color="#ff0000"))
    cur_neg.addElement(CurrencySymbol(language="en", country="US", text="$"))
    cur_neg.addElement(Number(decimalplaces="2", minintegerdigits="1", grouping="true"))
    doc.styles.addElement(cur_neg)
    # link: the positive style uses the red style when value < 0
    cur_ns.addElement(Map(condition="value()>=0", applystylename="N-Currency"))
    cur_ns.addElement(Map(condition="value()<0", applystylename="N-Currency-Neg"))
    doc.styles.addElement(cur_ns)

    # --- cell styles bound to the data styles ---
    date_cell_style = Style(name="cell-date", family="table-cell", datastylename="N-Date")
    doc.automaticstyles.addElement(date_cell_style)
    cur_cell_style = Style(name="cell-currency", family="table-cell", datastylename="N-Currency")
    doc.automaticstyles.addElement(cur_cell_style)

    # --- apply per-column styles (skip header row) ---
    # column 0 -> Date, columns 2 & 3 -> Currency
    for r_idx, row in enumerate(new_table.getElementsByType(TableRow)):
        if r_idx == 0:
            continue
        for c_idx, cell in enumerate(row.getElementsByType(TableCell)):
            if c_idx == 0:
                cell.setAttribute("stylename", "cell-date")
                cell.setAttribute("valuetype", "date")
            elif c_idx in (2, 3):
                cell.setAttribute("stylename", "cell-currency")
                cell.setAttribute("valuetype", "currency")

    doc.spreadsheet.addElement(new_table)
    doc.save(filepath)
    tmp.unlink()

def calculate_balance(expenses_df):
    row_list = []
    last_balance = None
    working_df = expenses_df.copy(deep=True)
    i = 1
    # for row in working_df.itertuples():
    #     working_df.
    for row in working_df.itertuples():
        delta = None
        if row.type == ExpenseType.SET_BALANCE:
            balance = row.amount
            if last_balance != None:
                delta = round(balance - last_balance, 2)
        elif last_balance == None:
            balance = row.amount
        else:
            balance = last_balance + row.amount
        balance = round(balance, 2)
        # row.balance = balance        
        working_df.at[row.Index, 'balance'] = balance
        if delta != None:
            working_df.at[row.Index, 'delta'] = delta
            print(f'{row.Index}\t{delta}')
            print(working_df.iloc[row.Index])
        # row.balance = balance
        # print(f'{str(row.date)[:10]}\t{row.amount}\t{row.type}\t{row.name}\t{row.balance}\t{balance}\t{last_balance}')
        last_balance = balance
        row_list.append(working_df.iloc[row.Index])
        print(row_list[-1].balance)
        # row_list.append(row)
    return pd.DataFrame(row_list)#.sort_values('date')

def get_recurring_expense_rows(recurring_expenses_df):
    expense_rows_list: list[ExpenseRow] = []

    for _, row in recurring_expenses_df.iterrows():
        date = datetime.strptime(str(row.date)[:10], date_format)
        if not pd.isna(row.end):
            row_end = datetime.strptime(str(row.end)[:10], date_format)
        else:
            row_end = end_date
        recurring_amount = row.amount
        while date <= end_date and date <= row_end:
            expense_row = ExpenseRow(name=row['name'], date=date.strftime(date_format),
                                     credit_card=row['credit_card'], amount=row['amount'], type=ExpenseType.RECURRING)
            expense_rows_list.append(expense_row)

            date += timedelta(weeks=cast(int, row.weeks), days=cast(int, row.days))
            date = add_months(date, row.months)
    
    return expense_rows_list

def set_manual_recurring_adjustments(expense_rows_list, adjustments_df):
    for _, row in adjustments_df.iterrows():
        # print(f'{row["name"]}\t{row["date_before"]}')
        for expense_row in expense_rows_list:
            if row['name'] == expense_row.name and str(row['date_before'])[:10] == expense_row.date:
                # print(f'adjusted expense {expense_row.name}\t{expense_row.date}')
                expense_row.date = str(row['date_after'])[:10]
                expense_row.amount = row['amount_after']
                expense_row.type = ExpenseType.ADJUSTED_RECURRING
                if expense_row.notes == '':
                    expense_row.notes = row['notes']
                else:
                    expense_row.notes += '\t' + row['notes']

def do_auto_recurring_adjustments():
    pass

def set_balances(expense_rows_list: list[ExpenseRow]):
    previous_balance: float = 0
    for expense_row in expense_rows_list:
        if expense_row.type == ExpenseType.SET_BALANCE:
            expense_row.balance = expense_row.amount
            expense_row.delta = expense_row.balance - previous_balance
        else:
            expense_row.balance = round(previous_balance + expense_row.amount, 2)
        previous_balance = expense_row.balance

def filter_by_start_date(expense_rows_list):
    while len(expense_rows_list) > 0:
        if expense_rows_list[0].date < start_date.strftime(date_format):
            expense_rows_list.pop(0)
        else:
            break

def main():
    spreadsheet_file = pd.ExcelFile(expenses_file)
    recurring_expenses_df = pd.read_excel(spreadsheet_file, recurring_expenses_sheet, engine='odf').assign(type=cast(Any, ExpenseType.RECURRING))
    adjustments_df = pd.read_excel(spreadsheet_file, recurring_expense_adjustments_sheet, engine='odf')
    balance_df = pd.read_excel(spreadsheet_file, balances_sheet, engine='odf').assign(type=cast(Any, ExpenseType.SET_BALANCE))
    balance_df['name'] = 'Set balance'
    one_time_df = pd.read_excel(spreadsheet_file, one_time_expenses_sheet, engine='odf').assign(type=cast(Any, ExpenseType.ONE_TIME))
    expenses_df = pd.concat([balance_df, one_time_df])
    
    # expense_rows_list = []
    # for _, row in expenses_df.iterrows():
    #     expense_row = Expense_Row(name=row['name'], date=row['date'])
    records = cast(list[dict[str, Any]], expenses_df.to_dict("records"))
    expense_rows_list = [ExpenseRow(**row) for row in records]

    expense_rows_list += get_recurring_expense_rows(recurring_expenses_df)
    set_manual_recurring_adjustments(expense_rows_list, adjustments_df)

    expense_rows_list.sort()
    set_balances(expense_rows_list)
    filter_by_start_date(expense_rows_list)

    output = 'date\tname\tamount\tbalance\ttype\tdelta\n'
    print('date\tname\tamount\tbalance\ttype\tdelta')
    for expense_row in expense_rows_list:
        output += str(expense_row) + '\n'
        print(expense_row)
    # pyperclip.copy(output)

    expenses_df = pd.DataFrame([{'date': pd.Timestamp(row.date), 'name': row.name, 'amount': row.amount, 'balance': row.balance, 'type': row.type, 'delta': row.delta} for row in expense_rows_list])
    save_df_to_ods(expenses_df[['date', 'name', 'amount', 'balance', 'type', 'delta']], expenses_file, results_sheet)

if __name__ == '__main__':
    try:
        main()
        print('done')
    except Exception:
        traceback.print_exc()
    time.sleep(5)
