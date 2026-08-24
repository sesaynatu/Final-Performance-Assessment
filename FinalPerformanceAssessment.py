# Final Performance Assessment
# Student ID: Tapses1661

import os
import csv
import pandas as pd
import matplotlib.pyplot as plt
import openpyxl

from openpyxl.chart import Reference, PieChart
from datetime import date


# Change to the required FinalExam folder
os.chdir(r"C:\FinalExam")

# Get today's date for the chart titles
today = date.today().strftime("%B %d, %Y")


def askUser():
    total = 0

    # This loop asks the user for five numbers.
    # Each number is added to the running total.
    for i in range(5):
        number = float(input("Enter a number: "))
        total += number

    print("The total of your five numbers is:", total)


def askIncome():

    # Open final.csv in append mode so the original records are kept.
    with open("final.csv", "a", newline="") as file:
        writer = csv.writer(file)

        # This loop asks for five names and five annual incomes.
        # Each name and income is added as a new row in final.csv.
        for i in range(5):
            name = input("Enter a name: ")
            income = int(input("Enter annual income: "))

            writer.writerow([name, income])

    print("Five new income records were added to final.csv.")


def excelPie():

    # Read final.csv.
    # header=None is used because final.csv does not contain a header row.
    df = pd.read_csv(
        "final.csv",
        header=None,
        names=["Name", "Income"]
    )

    # Convert the CSV data into an Excel worksheet.
    df.to_excel("final.xlsx", index=False)

    # Open the newly created Excel workbook.
    wb = openpyxl.load_workbook("final.xlsx")

    # Select the active worksheet.
    ws = wb.active

    # Find the last row containing data.
    rows = ws.max_row

    # Create a reference to the income values.
    # min_row=2 skips the Excel column heading.
    data = Reference(
        ws,
        min_col=2,
        min_row=2,
        max_row=rows
    )

    # Create a reference to the names.
    labels = Reference(
        ws,
        min_col=1,
        min_row=2,
        max_row=rows
    )

    # Create a new pie chart.
    pie = PieChart()

    # Add the income data to the pie chart.
    pie.add_data(data)

    # Add the names as the pie chart categories.
    pie.set_categories(labels)

    # Add the Student ID and today's date as the chart title.
    pie.title = "Tapses1661 " + today

    # Set the pie chart height.
    pie.height = 12

    # Set the pie chart width.
    pie.width = 15

    # Add the pie chart to the Excel worksheet.
    pie.anchor = "D2"
    ws.add_chart(pie)

    # Save the completed Excel workbook.
    wb.save("final.xlsx")

    print("Excel pie chart saved in final.xlsx.")


def verticalBar():

    # Read final.csv.
    # header=None ensures Randy is treated as data instead of a heading.
    df = pd.read_csv(
        "final.csv",
        header=None,
        names=["Name", "Income"]
    )

    names = df["Name"].tolist()
    incomes = df["Income"].astype(int).tolist()

    # Create a vertical bar graph using all names and incomes.
    plt.bar(names, incomes)

    plt.xlabel("Name")
    plt.ylabel("Annual Income")

    # Add Student ID and today's date to the graph title.
    plt.title("Tapses1661 " + today)

    plt.xticks(rotation=45)
    plt.tight_layout()

    plt.show()


# Run all four required functions
askUser()
askIncome()
excelPie()
verticalBar()
