"""
gui.py — modern CrystalTimetable-style UI
wired to timetable generator logic (main.py / TimetableGenerator).
"""

import os
import sys

# ensure project root is on path BEFORE importing project modules
PROJECT_ROOT = os.path.abspath(os.path.dirname(__file__))
if PROJECT_ROOT not in sys.path:
    sys.path.insert(0, PROJECT_ROOT)

import shutil
import threading
import time
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import uuid

# safe imports (after sys.path set)
from file_manager import FileManager
from main import TimetableGenerator
from seating_arrangement import SeatingArrangementGenerator
from hub import TARGET_SEMESTERS

# ------------------------------------------------------------
# Redirect logs to GUI terminal
# ------------------------------------------------------------
class GuiLogger:
    def __init__(self, textbox):
        self.textbox = textbox
        self.lock = threading.Lock()

    def write(self, data):
        if not data:
            return
        with self.lock:
            try:
                self.textbox.configure(state="normal")
                self.textbox.insert("end", data)
                self.textbox.see("end")
                self.textbox.configure(state="disabled")
            except tk.TclError:
                sys.__stdout__.write(data)

    def flush(self):
        pass


# ------------------------------------------------------------
# Main GUI Class (Crystal UI style)
# ------------------------------------------------------------
class TimetableUI:
    def __init__(self, root):
        self.root = root
        self.root.title("📅 Academic & Exam Timetable Scheduler")
        self.root.geometry("1150x700")
        self.root.configure(bg="#f0f3f7")

        self.files = {
            "course_data.xlsx": {"path": None, "label": None},
            "classroom_data.xlsx": {"path": None, "label": None},
            "faculty_availability.xlsx": {"path": None, "label": None},
            "student_data.xlsx": {"path": None, "label": None},
        }

        self.setup_styles()
        self.build_layout()

        self._orig_stdout = sys.stdout
        self._orig_stderr = sys.stderr
        self.logger = GuiLogger(self.terminal)
        self.running = False

    # --------------------------------------------------------
    def setup_styles(self):
        style = ttk.Style()
        try:
            style.theme_use("clam")
        except Exception:
            pass

        style.configure(
            "FlatButton.TLabel",
            background="#0052cc",
            foreground="white",
            font=("Segoe UI", 11, "bold"),
            padding=10
        )

    # --------------------------------------------------------
    def build_layout(self):
        top = tk.Frame(self.root, bg="#0052cc", height=60)
        top.pack(fill="x")
        tk.Label(
            top,
            text="📅 Academic & Exam Timetable Scheduler",
            fg="white",
            bg="#0052cc",
            font=("Segoe UI", 22, "bold")
        ).pack(pady=10)

        btn_row = tk.Frame(self.root, bg="#f0f3f7")
        btn_row.pack(fill="x", pady=12)

        self.add_button(btn_row, "📂 Load Course Data", lambda: self.pick("course_data.xlsx"), "#0052cc").pack(side="left", padx=8)
        self.add_button(btn_row, "📂 Load Classroom Data", lambda: self.pick("classroom_data.xlsx"), "#28a745").pack(side="left", padx=8)
        self.add_button(btn_row, "📂 Load Faculty Availability", lambda: self.pick("faculty_availability.xlsx"), "#6f42c1").pack(side="left", padx=8)
        self.add_button(btn_row, "📂 Load Student Data", lambda: self.pick("student_data.xlsx"), "#e83e8c").pack(side="left", padx=8)

        self.add_button(btn_row, "📁 Choose Output Folder", self.choose_output, "#fd7e14").pack(side="left", padx=8)

        act_row = tk.Frame(self.root, bg="#f0f3f7")
        act_row.pack(fill="x", pady=5)

        self.add_button(act_row, "⚡ Generate Academic Timetable", self.run_academic, "#17a2b8").pack(side="left", padx=10)
        self.add_button(act_row, "🧪 Generate Exam Timetable", self.run_exam, "#dc3545").pack(side="left", padx=10)
        self.add_button(act_row, "🚀 Generate ALL", self.run_all, "#20c997").pack(side="left", padx=10)

        label_frame = tk.Frame(self.root, bg="#f0f3f7")
        label_frame.pack(fill="x", pady=8)

        for i, key in enumerate(self.files.keys()):
            lbl = tk.Label(
                label_frame,
                text=f"{key}: (not selected)",
                font=("Segoe UI", 10),
                bg="#f0f3f7",
                fg="#444"
            )
            lbl.grid(row=i, column=0, sticky="w", padx=20, pady=2)
            self.files[key]["label"] = lbl

        term_frame = tk.Frame(self.root, bg="#e9ecef")
        term_frame.pack(fill="both", expand=True, padx=12, pady=12)

        self.terminal = scrolledtext.ScrolledText(
            term_frame,
            wrap="word",
            bg="#1b1f22",
            fg="#00ff95",
            insertbackground="#00ff95",
            font=("Consolas", 11),
            state="disabled"
        )
        self.terminal.pack(fill="both", expand=True)

    # --------------------------------------------------------
    def add_button(self, parent, text, command, color):
        btn = tk.Label(
            parent,
            text=text,
            bg=color,
            fg="white",
            font=("Segoe UI", 11, "bold"),
            padx=12,
            pady=8,
            cursor="hand2"
        )
        btn.bind("<Button-1>", lambda e: command())
        btn.bind("<Enter>", lambda e: btn.configure(bg="#003d99"))
        btn.bind("<Leave>", lambda e: btn.configure(bg=color))
        return btn

    # --------------------------------------------------------
    def pick(self, key):
        path = filedialog.askopenfilename(
            title=f"Select {key}",
            filetypes=[("Excel Files", "*.xlsx")]
        )
        if not path:
            return

        self.files[key]["path"] = path
        self.files[key]["label"].configure(
            text=f"{key}: {os.path.basename(path)}",
            fg="green"
        )
        self.log(f"[+] Selected {key}: {path}\n")

    def choose_output(self):
        path = filedialog.askdirectory()
        if not path:
            return
        FileManager.OUTPUT_DIR = path
        self.log(f"[+] Output directory set: {path}\n")

    # --------------------------------------------------------
    def prepare_inputs(self):
        FileManager.setup_directories()

        temp_id = uuid.uuid4().hex[:8]
        input_dir = os.path.join(FileManager.INPUT_DIR, f"run_{temp_id}")
        os.makedirs(input_dir, exist_ok=True)

        FileManager.INPUT_DIR = input_dir

        required = ["course_data.xlsx", "classroom_data.xlsx"]
        for req in required:
            if not self.files[req]["path"]:
                messagebox.showerror("Missing File", f"{req} is not selected!")
                return False

        for name, info in self.files.items():
            if info["path"]:
                dst = os.path.join(input_dir, name)
                try:
                    shutil.copyfile(info["path"], dst)
                    self.log(f"[+] Copied {info['path']} → {dst}\n")
                except PermissionError:
                    self.log(f"[!] File open in Excel: {name}\n")
                    return False
                except Exception as e:
                    self.log(f"[!] Copy failed ({name}): {e}\n")
                    return False

        return True

    # --------------------------------------------------------
    def run_thread(self, mode):
        if self.running:
            self.log("[!] Process already running...\n")
            return

        if not self.prepare_inputs():
            return

        def worker():
            self.running = True
            sys.stdout = self.logger
            sys.stderr = self.logger

            self.log(f"\n🚀 Starting Mode: {mode}\n\n")

            try:
                generator = TimetableGenerator()
                print("Starting Timetable Generator...")
                generator.setup_environment()
                generator.get_data_summary()

                # Academic Timetable
                if mode in ("academic", "all"):
                    success_count = generator.generate_timetables()

                    print("\n" + "="*80)
                    print("GENERATING SEMESTER 7 UNIFIED TIMETABLE")
                    print("="*80)

                    try:
                        if generator.excel_sheet_exporter.export_semester7_timetable():
                            print("SUCCESS: Semester 7 timetable generated")
                        else:
                            print("FAILED: Semester 7 timetable generation failed")
                    except Exception as e:
                        print(f"ERROR generating Semester 7 timetable: {e}")
                        import traceback
                        traceback.print_exc()

                    generator.print_summary(success_count, len(TARGET_SEMESTERS))

                # Exam Timetable
                if mode in ("exam", "all"):
                    print("\n" + "="*80)
                    print("GENERATING EXAM TIMETABLE")
                    print("="*80)
                    try:
                        if generator.examination_scheduler.export_exam_timetable():
                            print("SUCCESS: Exam timetable generated")
                        else:
                            print("FAILED: Exam timetable generation failed")
                    except Exception as e:
                        print(f"ERROR generating exam timetable: {e}")
                        import traceback
                        traceback.print_exc()

                # Room Conflicts
                try:
                    conflicts = generator.timeTable_Scheduler.validate_room_conflicts()
                    if conflicts:
                        print("\nROOM ALLOCATION CONFLICTS DETECTED:")
                        for c in conflicts:
                            sem = c.get('semester')
                            day = c.get('day')
                            slot = c.get('slot')
                            room = c.get('room')
                            entries = "; ".join([f"{d}:{crs} ({s})" for d, crs, s in c.get('entries', [])])
                            print(f"  - {sem} {day} {slot} | Room {room} -> {entries}")
                    else:
                        print("\nNo room allocation conflicts detected.")
                except Exception as e:
                    print("\nRoom conflict validation error:")
                    import traceback
                    traceback.print_exc()

                # Seating
                try:
                    print("\n" + "="*80)
                    print("GENERATING SEATING ARRANGEMENTS")
                    print("="*80)
                    seating_gen = SeatingArrangementGenerator(generator.data_frames, generator.timeTable_Scheduler)
                    seating_success = seating_gen.generate_seating_arrangements()
                    print("SUCCESS: Seating arrangements generated" if seating_success else "FAILED: Seating arrangement generation failed")
                except Exception as e:
                    print(f"ERROR generating seating arrangements: {e}")
                    import traceback
                    traceback.print_exc()

            except Exception as e:
                print(f"ERROR: {e}")
                import traceback
                traceback.print_exc()

            finally:
                self.log("\n✔ Task Completed.\n")
                sys.stdout = self._orig_stdout
                sys.stderr = self._orig_stderr
                self.running = False

        threading.Thread(target=worker, daemon=True).start()

    # --------------------------------------------------------
    def run_academic(self): self.run_thread("academic")
    def run_exam(self): self.run_thread("exam")
    def run_all(self): self.run_thread("all")

    # --------------------------------------------------------
    def log(self, text):
        ts = time.strftime("%H:%M:%S")
        if not text.endswith("\n"):
            text += "\n"
        self.logger.write(f"[{ts}] {text}")


# ------------------------------------------------------------
if __name__ == "__main__":
    root = tk.Tk()
    app = TimetableUI(root)
    root.mainloop()
