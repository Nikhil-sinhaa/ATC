---

# 📅 Automatic Timetable Generator – IIIT Dharwad

### **Team Crystal Bits**

A complete Academic + Exam Timetable Scheduling System
**Under the guidance of Dr. Vivekraj**

---

## ⭐ Project Overview

This project automates the generation of **Academic Timetables**, **Exam Timetables**, **Semester-7 Unified Basket Timetables**, and **Seating Arrangements** for IIIT Dharwad.

It replaces the manual scheduling process with a **fast, reliable, Excel-based automated system** supported by a full **GUI application**.

---

# 👥 Team Crystal Bits

| Name             | Username       | Contributions                                                                                                               |
| ---------------- | -------------- | --------------------------------------------------------------------------------------------------------------------------- |
| **Sugyan Singh** | Alex McDominey | `schedule_generator.py`, `main.py`, `gui.py`                                                                                |
| **Nitish Yadav** | — Nitish Yadav     | `config.py`, `excel_exporter.py`, `excel_loader.py`, `file_manager.py`                                                      |
| **Nikhil Sinha** | — Nikhil-sinhaa    | `exam_scheduler.py`, `seating_arrangement.py`                                                                               |
| **Naveena Sree** | — Naveena24146    | Dataset creation — `classrooms.xlsx`, `courses.xlsx`, `student_data.xlsx`, `faculty_availability.xlsx`, and `check_data.py` |

---

## 🧑‍🏫 Faculty Guide

**Dr. Vivekraj**
Department of Computer Science and Engineering
IIIT Dharwad

We sincerely thank our faculty guide for his guidance throughout this project.

---

# 🚀 Features

### ✔ Academic Timetable Generation

* Pre-Mid + Post-Mid
* Department-wise and semester-wise outputs
* Parallel lab slot handling
* Combined classes & electives
* Conflict-free scheduling
* Automatic Excel export

### ✔ Exam Timetable Generation

* Collision-free exam slots
* Student clash detection
* Department-wise exam breakdown
* Fully formatted Excel sheets

### ✔ Unified Semester-7 Basket Timetable

Automatically merges Basket A, B, C schedules into a clean unified Excel sheet.

### ✔ Seating Arrangement Generator

* Classroom capacity based
* Mixed branch seating
* Roll number grouping
* Room-wise Excel outputs

### ✔ Conflict Detection

* Room allocation conflicts
* Faculty scheduling conflicts
* Duplicate slot detection

### ✔ Easy-to-Use GUI (Tkinter)

* Load Excel input files
* Choose output folder
* Generate academic/exam/all timetables
* Live console log (dark-themed terminal)
* Runs in background threads (UI never freezes)

---

# 📦 Folder Structure (Updated)

```
Automatic-Time-Table-Final_2.0/
│
├── gui.py
├── main.py
├── schedule_generator.py
├── exam_scheduler.py
├── seating_arrangement.py
│
├── config.py
├── excel_loader.py
├── excel_exporter.py
├── file_manager.py
│
├── sdtt_input/                           # ← All Excel input files are inside this folder
│     ├── classrooms.xlsx
│     ├── courses.xlsx
│     ├── faculty_availability.xlsx
│     ├── student_data.xlsx
│ 
├── check_data.py
│
└── README.md
```

---

# 🛠️ Requirements

To run this software, install the following:

### ✔ Python Version

```
Python 3.10 or newer
```

### ✔ Required Python Libraries

Install using pip:

```
pip install pandas
pip install openpyxl
pip install xlrd
pip install numpy
```

### ✔ Optional (for GUI stability)

```
pip install tk
```

> 📝 Most Python installations on Windows already include Tkinter by default.

### ✔ Recommended

Install all required packages with one command:

```
pip install pandas openpyxl xlrd numpy
```

---

# ▶️ How to Run

## 🔹 **Using the GUI (Recommended)**

```
python gui.py
```

Then:

1. Load the Excel files from the **sdtt_input/** folder
2. Select an output directory
3. Click:

   * **Generate Academic Timetable**
   * **Generate Exam Timetable**
   * **Generate ALL**

---

## 🔹 Using the Terminal (CLI Version)

```
python main.py
```

This will run the **entire pipeline** automatically:

* Academic timetables
* Unified semester-7 timetable
* Exam timetable
* Seating arrangement

---

# 📥 Input Files (Inside `sdtt_input/`)

All required input files must be placed inside the `sdtt_input` directory:

* `courses.xlsx`
* `classrooms.xlsx`
* `faculty_availability.xlsx`
* `student_data.xlsx`

### Sanity Checking Script

```
sdtt_input/check_data.py
```

---

# 📤 Outputs Generated

After running, the tool generates:

### ✔ Academic Timetables

* Department + Semester wise sheets
* Pre-Mid & Post-Mid
* Course summary

### ✔ Semester 7 Unified Timetable

* Basket A + B + C combined

### ✔ Exam Timetable

* Unified scheduling
* Conflict-free

### ✔ Seating Arrangement

* Room-wise Excel outputs
* Roll number distribution

All outputs are saved in the **chosen output folder**.

---

# 🔧 Internal Architecture

### 📘 Academic Timetable

* Slot-based greedy algorithm
* Faculty availability
* Room capacity and allocation
* Automatic conflict resolution

### 📕 Exam Scheduler

* Prevents student exam clashes
* Balanced day distribution
* Generates department-wise sheets

### 📗 Seating Arrangement

* Capacity-based seating
* Multi-department mixing
* Room allocation logic

---

# 📈 Future Improvements

* PDF timetable export
* Faculty workload optimizer
* Web application (Flask/Django)
* Notification system for students
* Multi-semester auto-planning

---

# 🙏 Acknowledgment

We thank **Dr. Vivekraj** for his guidance, suggestions, and continuous support throughout the project.

---

# 💙 Developed with dedication by

# **Team Crystal Bits — IIIT Dharwad**

---