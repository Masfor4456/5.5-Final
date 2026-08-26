import csv
import matplotlib.pyplot as plt
from openpyxl import Workbook
from openpyxl.chart import PieChart, Reference
from datetime import datetime


def askUser():
    total = 0

    # Loop five times to ask the user for five numbers and add them together.
    for i in range(5):
        number = int(input("Please enter a number: "))
        total += number

    print("The sum of the 5 numbers entered is:", total)


def askIncome():
    path = r"C:\Users\Mason\OneDrive - ECPI University\Python\FinalExam\final.csv"

    # Loop five times to ask for a name and annual income and append each entry to final.csv.
    with open(path, "a", newline="") as csvfile:
        writer = csv.writer(csvfile)

        for i in range(5):
            name = input("Please enter a name: ")
            income = int(input("Please enter their income: "))
            writer.writerow([name, income])


def excelPie():
    path = r"C:\Users\Mason\OneDrive - ECPI University\Python\FinalExam\final.csv"

    names = []
    incomes = []

    with open(path, "r", newline="") as csvfile:
        reader = csv.reader(csvfile)

        for row in reader:
            names.append(row[0])
            incomes.append(int(row[1]))

    workbook = Workbook()
    worksheet = workbook.active

    for i in range(len(names)):
        worksheet.cell(row=i + 1, column=1, value=names[i])
        worksheet.cell(row=i + 1, column=2, value=incomes[i])

    # Create a pie chart for the income data.
    chart = PieChart()

    # Select the income values from column B for the pie chart.
    data = Reference(worksheet, min_col=2, min_row=1,
                     max_row=len(incomes))

    # Select the names from column A to use as the pie chart labels.
    labels = Reference(worksheet, min_col=1, min_row=1,
                       max_row=len(names))

    # Add the income data to the pie chart.
    chart.add_data(data, titles_from_data=False)

    # Add the names as categories for the pie chart.
    chart.set_categories(labels)

    # Set the title of the pie chart using the Student ID and today's date.
    chart.title = "masfor4456 " + datetime.now().strftime("%B %d, %Y")

    # Add the pie chart to the Excel worksheet.
    worksheet.add_chart(chart, "D2")

    # Save the Excel workbook in the FinalExam folder.
    workbook.save(
        r"C:\Users\Mason\OneDrive - ECPI University\Python\FinalExam\final.xlsx"
    )


def verticalBar():
    path = r"C:\Users\Mason\OneDrive - ECPI University\Python\FinalExam\final.csv"

    names = []
    incomes = []

    with open(path, "r", newline="") as csvfile:
        reader = csv.reader(csvfile)

        for row in reader:
            names.append(row[0])
            incomes.append(int(row[1]))

    # Create a vertical bar graph using the names and income values.
    plt.bar(names, incomes)

    # Set the graph title using the Student ID and today's date.
    plt.title("masfor4456 " + datetime.now().strftime("%B %d, %Y"))

    # Label the horizontal axis with the names.
    plt.xlabel("Name")

    # Label the vertical axis with the income values.
    plt.ylabel("Income")

    # Display the vertical bar graph.
    plt.show()


def main():
    askUser()
    askIncome()
    excelPie()
    verticalBar()


main()
