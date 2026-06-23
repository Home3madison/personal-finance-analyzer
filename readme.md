# Personal Finance Analyzer

Personal Finance Analyzer is a small Python project for analyzing personal expenses from a CSV file.
The program calculates total expenses, expenses by category, category percentages, daily expenses, budget status, and creates an Excel report with charts.

## Features

- Reads expense data from a CSV file
- Calculates total expenses
- Calculates average expense
- Groups expenses by category
- Calculates percentage by category
- Calculates daily expenses
- Creates an Excel report
- Creates charts

## Technologies

- Python
- pandas
- openpyxl
- matplotlib

## Input Data

The input CSV file should contain the following columns:

text
date, category, amount, payment_method, comment

Example:

csv
date,category,amount,payment_method,comment
2026-06-01,Food,450,Cash,Lunch
2026-06-01,Transport,80,Card,Bus
2026-06-02,Clothes,2500,Card,Shoes

## Installation

Install the required libraries:

bash
pip install -r requirements.txt

## How to Run

Run the program:

python main.py

## Output

The program creates files in the `output` folder:

- Excel report
- charts
- text summary

## What I Learned

In this project, I practiced:

- working with CSV files
- data analysis with pandas
- grouping and sorting data
- calculating financial metrics
- creating Excel reports
- formatting Excel files
- creating charts with matplotlib

---

Personal Finance Analyzer

Personal Finance Analyzer ist mein erstes kleines Python-Projekt zur Analyse persönlicher Ausgaben.
In diesem Projekt arbeite ich mit einer CSV-Datei, in der verschiedene Ausgaben gespeichert sind. Das Programm liest diese Daten ein, berechnet die Gesamtausgaben, die durchschnittlichen Ausgaben, die Ausgaben nach Kategorien und die täglichen Ausgaben.
Mit diesem Projekt habe ich geübt, wie man mit Python Daten verarbeitet, analysiert und verständlich darstellt. Dabei habe ich vor allem mit pandas, openpyxl und matplotlib gearbeitet.
