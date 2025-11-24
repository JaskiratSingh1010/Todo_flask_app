# from flask import Flask, render_template, request, redirect

# app = Flask(__name__)

# tasks = []

# @app.route('/')
# def index():
#     return render_template('index.html', tasks=tasks)

# @app.route('/add', methods=['POST'])
# def add_task():
#     date = request.form['date']
#     name = request.form['name']
#     description = request.form['description']
#     status = request.form['status']

#     tasks.append({
#         'date': date,
#         'name': name,
#         'description': description,
#         'status': status
#     })

#     return redirect('/')

# @app.route('/delete/<int:index>')
# def delete_task(index):
#     tasks.pop(index)
#     return redirect('/')

# if __name__ == "__main__":
#     app.run(debug=True)
from flask import Flask, render_template, request, redirect
from openpyxl import Workbook, load_workbook
import os

app = Flask(__name__)

EXCEL_FILE = "tasks.xlsx"

# Create Excel file if not exists
if not os.path.exists(EXCEL_FILE):
    wb = Workbook()
    ws = wb.active
    ws.title = "Tasks"
    ws.append(["Date", "Name", "Description", "Status"])
    wb.save(EXCEL_FILE)

# Read tasks from Excel
def read_tasks():
    wb = load_workbook(EXCEL_FILE)
    ws = wb.active
    tasks = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0] is not None:
            tasks.append({
                "date": row[0],
                "name": row[1],
                "description": row[2],
                "status": row[3]
            })
    return tasks

# Home page
@app.route('/')
def index():
    tasks = read_tasks()
    return render_template('index.html', tasks=tasks)

# Add task route
@app.route('/add', methods=['POST'])
def add_task():
    date = request.form['date']
    name = request.form['name']
    description = request.form['description']
    status = request.form['status']

    wb = load_workbook(EXCEL_FILE)
    ws = wb.active
    ws.append([date, name, description, status])

    # Safe save (prevents file lock conflict)
    temp_file = "temp_tasks.xlsx"
    wb.save(temp_file)

    # Replace old file
    if os.path.exists(EXCEL_FILE):
        os.remove(EXCEL_FILE)

    os.rename(temp_file, EXCEL_FILE)

    return redirect('/')


if __name__ == "__main__":
    # app.run(debug=True)
    app.run(host="0.0.0.0", port=5000, debug=True)

# Port = http://192.168.x.x:5000

