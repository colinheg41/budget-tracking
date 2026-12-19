#!/usr/bin/env python3
import pandas as pd
from datetime import datetime
from datetime import timedelta
from enum import Enum, auto
from pathlib import Path
from typing import Any, cast
from odf.opendocument import load
from odf.table import Table, TableCell, TableRow
from odf.style import Style, TextProperties, Map
from odf.number import (CurrencyStyle, DateStyle, Number,
                        CurrencySymbol, Day, Month, Year, Text as DText)
import time

date_format = '%Y-%m-%d'

expenses_file = 'expenses.ods'
recurring_expenses_sheet = 'recurring_expenses'
recurring_expense_adjustments_sheet = 'recurring_expense_adjustments'
one_time_expenses_sheet = 'one_time_expenses'
balances_sheet = 'balances'
results_sheet = 'results'

class ExpenseType(Enum):
    SET_BALANCE = auto()
    ONE_TIME = auto()
    RECURRING = auto()
    ADJUSTED_RECURRING = auto()
    # RECURRING_FIXED = auto()
    # RECURRING_VARIABLE = auto()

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

def main():
    spreadsheet_file = pd.ExcelFile(expenses_file)
    recurring_expenses_df = pd.read_excel(spreadsheet_file, recurring_expenses_sheet, engine='odf').assign(type=ExpenseType.RECURRING)
    adjustments_df = pd.read_excel(spreadsheet_file, recurring_expense_adjustments_sheet, engine='odf')
    balance_df = pd.read_excel(spreadsheet_file, balances_sheet, engine='odf').assign(type=ExpenseType.SET_BALANCE)
    one_time_df = pd.read_excel(spreadsheet_file, one_time_expenses_sheet, engine='odf').assign(type=ExpenseType.ONE_TIME)
    expenses_df = pd.concat([balance_df, one_time_df])
    expenses_row_list = []

    start_date = datetime.strptime('2026-06-14', date_format)
    end_date = datetime.strptime('2028-02-01', date_format)

    for row in recurring_expenses_df.itertuples():
        date = datetime.strptime(str(row.date)[:10], date_format)
        if not pd.isna(row.end):
            row_end = datetime.strptime(str(row.end)[:10], date_format)
        else:
            row_end = end_date
        recurring_amount = row.amount
        while date <= end_date and date <= row_end:
            row_str = str(row)
            if date < start_date:
                date += timedelta(weeks=row.weeks, days=row.days)
                date = add_months(date, row.months)
                continue
            # check for adjustment
            adjustment_row = adjustments_df.loc[(adjustments_df['name'] == row.name) & (adjustments_df['date_before'] == date)]
            if len(adjustment_row) > 0:
                recurring_expenses_df.at[row.Index, 'amount'] = adjustment_row.amount_after
                date_after = str(adjustment_row.date_after).split(' ')[3][:10]
                new_date = datetime.strptime(date_after, date_format)
                timestamp = pd.Timestamp(new_date.strftime(date_format))
            else:
                timestamp = pd.Timestamp(date.strftime(date_format))
            
            recurring_expenses_df.at[row.Index, 'date'] = timestamp
            # expenses_row_list.append(row._asdict())
            expenses_row_list.append(recurring_expenses_df.iloc[row.Index])

            recurring_expenses_df.at[row.Index, 'amount'] = recurring_amount # reset amount for future occurences in case there was an adjustment
            date += timedelta(weeks=row.weeks, days=row.days)
            date = add_months(date, row.months)

    expenses_df = pd.concat([expenses_df, pd.DataFrame(expenses_row_list)]).sort_values(
        by=['date', 'type'],
        ascending=[True, False],
        key=lambda col: col.apply(lambda x: x.value) if col.name == 'type' else col
    ).reset_index()
    # print(expenses_df.to_string())
    # expenses_df = expenses_df.assign(balance=0)
    expenses_df['balance'] = float(0)
    expenses_df = calculate_balance(expenses_df)
    print(expenses_df[['date', 'name', 'amount', 'balance', 'type', 'delta']].to_string())
    save_df_to_ods(expenses_df[['date', 'name', 'amount', 'balance', 'type', 'delta']], expenses_file, results_sheet)




if __name__ == '__main__':
    try:
        main()
        print('done')
    except:
        print('error')
    time.sleep(5)
