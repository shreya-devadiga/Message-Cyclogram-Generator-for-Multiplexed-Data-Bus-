import tkinter as tk
from tkinter import ttk
from openpyxl import Workbook
from openpyxl import load_workbook
from tkinter import messagebox
import os


class TableApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Data Table")

        self.data = []
        self.cyclogram_data = self.create_cyclogram_data()
        self.entries_exist = False

        self.paned_window = tk.PanedWindow(self.root, orient=tk.HORIZONTAL, sashwidth=5, sashrelief=tk.SUNKEN)
        self.paned_window.pack(fill=tk.BOTH, expand=True)
        self.message_frame = tk.Frame(self.paned_window)
        self.cyclogram_frame = tk.Frame(self.paned_window)
        self.paned_window.add(self.message_frame)
        self.paned_window.add(self.cyclogram_frame)

        self.cyclogram_table = self.initialize_cyclogram_table()

        self.create_message_inputs()
        self.create_table()
        self.create_excel_button()
        self.create_import_button()
        self.create_cyclogram_button()
        self.create_export_cyclogram_button()

    def initialize_cyclogram_table(self):
        cyclogram_table = tk.LabelFrame(self.cyclogram_frame, text="Cyclogram Table", fg="white", bg="black")
        cyclogram_table.grid(row=1, column=0, columnspan=5, sticky="nsew")
        return cyclogram_table

    def create_message_inputs(self):
        label_msg = tk.Label(self.message_frame, text="Message:", fg='black')
        label_msg.grid(row=0, column=0)
        self.entry_msg_name = tk.Entry(self.message_frame, fg='blue')
        self.entry_msg_name.grid(row=1, column=0)

        label_msg_type = tk.Label(self.message_frame, text="Message Type:", fg='black')
        label_msg_type.grid(row=0, column=1)
        self.combo_msg_type = tk.StringVar(value="RT-RT")
        self.combobox_msg_type = tk.OptionMenu(self.message_frame, self.combo_msg_type, "RT-RT", "RT-BC", "BC-RT")
        self.combobox_msg_type.grid(row=1, column=1)

        label_word_count = tk.Label(self.message_frame, text="No. of Words:", fg='black')
        label_word_count.grid(row=0, column=2)

        self.combo_word_count = tk.StringVar()
        self.combo_word_count.set("1")
        self.word_count_choices = ["1 ", "2 ", "3 ", "4 ", "5 ", "6 ",
                                   "7 ", "8 ", "9 ", "10 ", "11 ", "12 ", "13 ",
                                   "14 ", "15 ", "16 ", "17 ", "18 ", "19 ", "20 ",
                                   "21 ", "22 ", "23 ", "24 ", "25 ", "26 ", "27 ",
                                   "28 ", "29 ", "30 ", "31 ", "32 "]
        self.dropdown_word_count = tk.OptionMenu(self.message_frame, self.combo_word_count, *self.word_count_choices)
        self.dropdown_word_count.grid(row=1, column=2)

        label_frequency = tk.Label(self.message_frame, text="Frequency(ms):", fg='black')
        label_frequency.grid(row=0, column=3)
        self.combo_frequency = tk.StringVar()
        self.combo_frequency.set("10")
        self.frequency_choices = ["10","20", "40", "80"]
        self.dropdown_frequency = tk.OptionMenu(self.message_frame, self.combo_frequency, *self.frequency_choices)
        self.dropdown_frequency.grid(row=1, column=3)

        add_button = tk.Button(self.message_frame, text="Add", command=self.add_to_table)
        add_button.grid(row=2, column=1, columnspan=1, sticky="nsew")

        clear_button = tk.Button(self.message_frame, text="Clear", command=self.clear_fields)
        clear_button.grid(row=2, column=2, columnspan=1, sticky="nsew")

    def add_to_table(self):
        msg_name = self.entry_msg_name.get()
        msg_type = self.combo_msg_type.get()
        words = self.combo_word_count.get()
        frequency = self.combo_frequency.get()

        if any(entry[0] == msg_name for entry in self.data):
            messagebox.showerror("Error",
                                 f"Message name '{msg_name}' already exists. Please use a unique message name.")
        else:
            self.data.append([msg_name, msg_type, words, frequency])
            self.entries_exist = True
            self.update_table()

    def clear_fields(self):
        self.entry_msg_name.delete(0, tk.END)
        self.combo_msg_type.set("RT-RT")
        self.combo_word_count.set("1")
        self.combo_frequency.set("10")

    def create_table(self):
        headers = ["Message Name", "Message Type", "No. of Words", "Frequency(ms)", "Actions"]
        for col, header in enumerate(headers):
            label = tk.Label(self.message_frame, text=header, borderwidth=1, relief="solid", fg="black")
            label.grid(row=5, column=col, sticky="nsew")

    def update_table(self):
        headers = ["Message Name", "Message Type", "No. of Words", "Frequency(ms)", "Actions"]
        for col, header in enumerate(headers):
            label = tk.Label(self.message_frame, text=header, borderwidth=1, relief="solid", fg="black")
            label.grid(row=5, column=col, sticky="nsew")

        for i, row in enumerate(self.data, start=6):
            for j, cell_value in enumerate(row):
                label = tk.Label(self.message_frame, text=cell_value, borderwidth=1, relief="solid", fg="blue")
                label.grid(row=i, column=j, sticky="nsew")

            actions_button = tk.Button(self.message_frame, text="Actions",
                                       command=lambda row=row, index=i: self.show_actions(row, index))
            actions_button.grid(row=i, column=len(row), sticky="nsew")

        if self.entries_exist:
            self.cyclogram_button.config(state=tk.NORMAL)
        else:
            self.cyclogram_button.config(state=tk.DISABLED)

    def show_actions(self, row, index):
        actions_window = tk.Toplevel(self.root)
        actions_window.title("Actions")

        edit_button = tk.Button(actions_window, text="Edit", command=lambda: self.edit_message(row, actions_window))
        edit_button.grid(row=0, column=0, padx=5, pady=5)

        delete_button = tk.Button(actions_window, text="Delete",
                                  command=lambda: self.delete_message(row, index, actions_window))
        delete_button.grid(row=0, column=1, padx=5, pady=5)

    def edit_message(self, row, actions_window):
        actions_window.destroy()
        edit_window = tk.Toplevel(self.root)
        edit_window.title("Edit Message")

        labels = ["Message Name", "Message Type", "No. of Words", "Frequency"]
        entry_vars = []

        for i, label_text in enumerate(labels):
            label = tk.Label(edit_window, text=label_text, fg="black")
            label.grid(row=i, column=0, sticky="w", padx=5, pady=5)

            entry_var = tk.StringVar()

            if label_text == "Message Name":
                entry_var.set(row[i])
                entry = tk.Entry(edit_window, textvariable=entry_var)
            else:
                entry_var.set(row[i]) if i < len(row) else entry_var.set("")
                if label_text == "Message Type":
                    entry = ttk.Combobox(edit_window, values=["RT-RT", "RT-BC", "BC-RT"], textvariable=entry_var)
                elif label_text == "No. of Words":
                    entry = ttk.Combobox(edit_window, values=self.word_count_choices, textvariable=entry_var)
                elif label_text == "Frequency":
                    entry = ttk.Combobox(edit_window, values=self.frequency_choices, textvariable=entry_var)

            entry.grid(row=i, column=1, sticky="w", padx=5, pady=5)
            entry_vars.append(entry_var)

        save_button = tk.Button(edit_window, text="Save", command=lambda: self.save_edit(edit_window, row, entry_vars))
        save_button.grid(row=len(labels), column=0, columnspan=2, pady=10)

    def delete_message(self, row, row_index, actions_window):
        for widget in self.message_frame.grid_slaves():
            if int(widget.grid_info()["row"]) == row_index:
                widget.grid_forget()

        if row in self.data:
            self.data.remove(row)
            self.entries_exist = bool(self.data)
            if self.entries_exist:
                self.cyclogram_button.config(state=tk.NORMAL)
            else:
                self.cyclogram_button.config(state=tk.DISABLED)

        actions_window.destroy()

    def save_edit(self, edit_window, original_row, entry_vars):
        try:
            index = self.data.index(original_row)
        except ValueError:

            print(f"Original row {original_row} not found in data.")
            edit_window.destroy()
            return

        edited_row = [entry_var.get() for entry_var in entry_vars]
        self.data[index] = edited_row
        edit_window.destroy()
        self.update_table()

    def create_excel_button(self):
        excel_button = tk.Button(self.message_frame, text="Export to Excel", command=self.export_to_excel)
        excel_button.grid(row=4, column=1, columnspan=2, sticky="nsew")

    def export_to_excel(self):
        workbook = Workbook()
        sheet = workbook.active

        headers = ["Message Name", "Message Type", "No. of Words", "Frequency"]
        sheet.append(headers)

        for row in self.data:
            sheet.append(row)

        file_path = "table_data.xlsx"
        workbook.save(file_path)
        print(f"Data exported to Excel ({file_path})")

        self.show_export_message(file_path)

    def create_import_button(self):
        import_button = tk.Button(self.message_frame, text="Import from Excel file", command=self.import_from_excel)
        import_button.grid(row=3, column=1, columnspan=2, sticky="nsew")

    def import_from_excel(self):
        try:
            workbook = load_workbook("table_data.xlsx")
            sheet = workbook.active
            self.data = [list(row) for row in sheet.iter_rows(values_only=True)]
            workbook.close()
            self.entries_exist = True
            self.update_table()
            print("Data imported from Excel to the table.")
        except FileNotFoundError:
            print("File not found or Error in importing from Excel")

    def create_cyclogram_button(self):
        self.cyclogram_button = tk.Button(self.cyclogram_frame, text="Cyclogram", command=self.generate_cyclogram,
                                         fg="black", state=tk.DISABLED)
        self.cyclogram_button.grid(row=100, column=0, columnspan=2, sticky="nsew")

    def generate_cyclogram(self):
        self.cyclogram_data = [[''] * 10 for _ in range(len(self.data))]

        for i, row in enumerate(self.data):
            msg_name = row[0]
            frequency = int(row[3])

            if frequency == 10:
                for j in range(8):
                    self.cyclogram_data[i][j] = msg_name
            elif frequency == 20:
                added = False
                for slot in self.cyclogram_data:
                    if slot[0] == '' and slot[2] == '' and slot[4] == '' and slot[6] == '':
                        slot[0] = msg_name
                        slot[2] = msg_name
                        slot[4] = msg_name
                        slot[6] = msg_name
                        added = True
                        break
                    elif slot[1] == '' and slot[3] == '' and slot[5] == '' and slot[7] == '':
                        slot[1] = msg_name
                        slot[3] = msg_name
                        slot[5] = msg_name
                        slot[7] = msg_name
                        added = True
                        break
            elif frequency == 40:
                added = False
                for slot in self.cyclogram_data:
                    if slot[0] == '':
                        if slot[4] == '':
                            slot[0] = msg_name
                            slot[4] = msg_name
                            added = True
                            break
                    elif slot[1] == '':
                        if slot[5] == '':
                            slot[1] = msg_name
                            slot[5] = msg_name
                            added = True
                            break
                    elif slot[2] == '':
                        if slot[6] == '':
                            slot[2] = msg_name
                            slot[6] = msg_name
                            added = True
                            break
                    elif slot[3] == '':
                        if slot[7] == '':
                            slot[3] = msg_name
                            slot[7] = msg_name
                            added = True
                            break

            elif frequency == 80:
                added = False
                for slot in self.cyclogram_data:
                    if slot[0] == '':
                            slot[0] = msg_name
                            added = True
                            break
                    elif slot[1] == '':
                            slot[1] = msg_name
                            added = True
                            break
                    elif slot[2] == '':
                            slot[2] = msg_name
                            added = True
                            break
                    elif slot[3] == '':
                            slot[3] = msg_name
                            added = True
                            break
                    elif slot[4] == '':
                            slot[4] = msg_name
                            added = True
                            break
                    elif slot[5] == '':
                            slot[5] = msg_name
                            added = True
                            break
                    elif slot[6] == '':
                            slot[6] = msg_name
                            added = True
                            break
                    elif slot[7] == '':
                            slot[7] = msg_name
                            added = True
                            break

        self.display_cyclogram_table()

    def display_cyclogram_table(self):
        for widget in self.cyclogram_table.winfo_children():
            widget.destroy()

        max_frequency = max(int(row[3]) for row in self.data) if self.data else 10
        allowed_slots = 1

        if max_frequency == 10:
            allowed_slots = 1
        elif max_frequency == 20:
            allowed_slots = 2
        elif max_frequency == 40:
            allowed_slots = 4
        elif max_frequency == 80:
            allowed_slots = 8

        headers = [f"Slot-{i + 1} ({max_frequency}ms)" for i in range(allowed_slots)]


        for i in range(len(self.cyclogram_data) + 1):
            self.cyclogram_table.grid_rowconfigure(i, weight=1)

        for i in range(allowed_slots):
            self.cyclogram_table.grid_columnconfigure(i, weight=1)


        for col, header in enumerate(headers):
            label = tk.Label(self.cyclogram_table, text=header, borderwidth=1, relief="solid", fg='black')
            label.grid(row=0, column=col, sticky="nsew")


        for i, row in enumerate(self.cyclogram_data, start=1):
            if any(msg_name != '' for msg_name in row):
                for j, msg_name in enumerate(row):
                    if j < allowed_slots:
                        label = tk.Label(self.cyclogram_table, text=msg_name, borderwidth=1, relief="solid", fg="blue")
                        label.grid(row=i, column=j, sticky="nsew")


        for col in range(allowed_slots):
            slot_load = sum(self.calculate_slot_load(row[col]) for row in self.cyclogram_data)
            percentage_label = tk.Label(self.cyclogram_table, text=f"{slot_load:.2f}%", borderwidth=1, relief="solid",
                                        fg="blue")
            percentage_label.grid(row=len(self.cyclogram_data) + 1, column=col, sticky="nsew")
        self.calculate_load()

    def calculate_load(self):
            slot_loads = [[self.calculate_slot_load(row[i]) for i in range(8)] for row in self.cyclogram_data]

            for col in range(8):
                slot_load = sum(slot_loads[i][col] for i in range(len(self.cyclogram_data)))



            overall_load = self.calculate_overall_load()
            if hasattr(self, "overall_load_label"):
                self.overall_load_label.config(text=f"Overall Load: {overall_load:.2f}%")
            else:
                overall_label = tk.Label(self.cyclogram_frame, text=f"Overall Load: {overall_load:.2f}%",
                                         borderwidth=1, relief="solid", fg="blue")
                overall_label.grid(row=len(self.cyclogram_data) + 3, column=0, columnspan=4, sticky="nsew")
                self.overall_load_label = overall_label


    def calculate_slot_load(self, msg_name):
            total_words = 0
            for row in self.data:
                if len(row) > 2 and row[0] == msg_name:
                    total_words += int(row[2])

            slot_load = total_words * 0.00002 / 0.02 * 100
            return slot_load

    def calculate_overall_load(self):
            total_load = sum(sum(self.calculate_slot_load(row[i]) for row in self.cyclogram_data) for i in range(4))
            overall_load = total_load * 0.00002 / 0.08 * 1000
            return overall_load

    def create_cyclogram_data(self):
            return []

    def create_export_cyclogram_button(self):
            export_cyclogram_button = tk.Button(self.cyclogram_frame, text="Export Cyclogram to Excel",
                                               command=self.export_cyclogram_to_excel)
            export_cyclogram_button.grid(row=100, column=2, columnspan=2, sticky="nsew")

    def export_cyclogram_to_excel(self):
            workbook = Workbook()
            sheet = workbook.active

            headers = ["Slot-1(20ms)", "Slot-2(20ms)", "Slot-3(20ms)", "Slot-4(20ms)"]
            sheet.append(headers)

            for row in self.cyclogram_data:
                sheet.append(row)

            file_path = "cyclogram_data.xlsx"
            workbook.save(file_path)
            print(f"cyclogram exported to Excel ({file_path})")

            # Display a message in a pop-up window
            self.show_export_message(file_path)

    def show_export_message(self, file_path):
            directory_path = os.getcwd()  # Get the current working directory
            export_message = f"Data exported to Excel:\nFile Path: {directory_path}\ {file_path}"
            messagebox.showinfo("Export Successful", export_message)

def main():
        root = tk.Tk()
        app = TableApp(root)
        root.state('zoomed')
        root.mainloop()

if __name__ == "__main__":
        main()