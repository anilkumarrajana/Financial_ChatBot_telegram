import telebot
import datetime
from openpyxl import Workbook, load_workbook
from collections import defaultdict

API_TOKEN = '7941033979:AAFTqs8HztzLj4P0tXukcP1XlTZRKTRVfi4'
bot = telebot.TeleBot(API_TOKEN)

# In-memory data
expense_data = defaultdict(list)

@bot.message_handler(commands=['start'])
def start_chat(message):
    bot.reply_to(message, "Welcome to the Financial Tracker Bot! Send your expense in the format: \nAmount, Description, Category")

@bot.message_handler(func=lambda message: ',' in message.text)
def log_expense(message):
    try:
        amount, description, category = map(str.strip, message.text.split(','))
        amount = float(amount)

        # Get current date and details
        now = datetime.datetime.now()
        date = now.strftime("%Y-%m-%d")
        month = now.strftime("%B")
        year = now.strftime("%Y")

        # Save to Excel
        file_name = f"Financial_Tracker_{year}.xlsx"
        sheet_name = month

        try:
            workbook = load_workbook(file_name)
            if sheet_name not in workbook.sheetnames:
                workbook.create_sheet(sheet_name)
        except FileNotFoundError:
            workbook = Workbook()
            workbook.create_sheet(sheet_name)

        sheet = workbook[sheet_name]
        if sheet.max_row == 1:
            sheet.append(["S.No", "Date", "Expense Amount", "Category", "Description"])

        s_no = sheet.max_row
        sheet.append([s_no, date, amount, category, description])
        workbook.save(file_name)

        bot.reply_to(message, f"Expense logged: ₹{amount} for {category} - {description}")
    except Exception as e:
        bot.reply_to(message, f"Error: {str(e)}")

@bot.message_handler(commands=['weekly_summary'])
def weekly_summary(message):
    try:
        # Generate weekly summary logic
        now = datetime.datetime.now()
        year = now.strftime("%Y")
        file_name = f"Financial_Tracker_{year}.xlsx"

        weekly_data = defaultdict(float)
        workbook = load_workbook(file_name)
        for sheet_name in workbook.sheetnames:
            sheet = workbook[sheet_name]
            for row in sheet.iter_rows(min_row=2, values_only=True):
                date = datetime.datetime.strptime(row[1], "%Y-%m-%d")
                if (now - date).days <= 7:
                    weekly_data[row[3]] += row[2]

        summary = "\n".join([f"{category}: ₹{amount}" for category, amount in weekly_data.items()])
        bot.reply_to(message, f"Weekly Summary:\n{summary}")
    except Exception as e:
        bot.reply_to(message, f"Error: {str(e)}")

@bot.message_handler(commands=['monthly_summary'])
def monthly_summary(message):
    try:
        # Generate monthly summary logic
        now = datetime.datetime.now()
        year = now.strftime("%Y")
        month = now.strftime("%B")
        file_name = f"Financial_Tracker_{year}.xlsx"

        monthly_data = defaultdict(float)
        workbook = load_workbook(file_name)
        if month in workbook.sheetnames:
            sheet = workbook[month]
            for row in sheet.iter_rows(min_row=2, values_only=True):
                monthly_data[row[3]] += row[2]

        summary = "\n".join([f"{category}: ₹{amount}" for category, amount in monthly_data.items()])
        bot.reply_to(message, f"Monthly Summary:\n{summary}")
    except Exception as e:
        bot.reply_to(message, f"Error: {str(e)}")

bot.polling()
