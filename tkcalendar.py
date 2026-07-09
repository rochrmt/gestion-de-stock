import calendar
import customtkinter as ctk
from datetime import datetime

class Calendar(ctk.CTkToplevel):
    def __init__(self, parent, entry_widget=None):
        super().__init__(parent)
        self.title("Calendrier")
        self.geometry("320x280")
        self.transient(parent)
        self.grab_set()

        self.entry_widget = entry_widget
        self.selected_date = None

        self.cal = calendar.Calendar()
        self.year = datetime.now().year
        self.month = datetime.now().month

        self.header_frame = ctk.CTkFrame(self, corner_radius=0)
        self.header_frame.pack(fill=ctk.X, pady=5)

        self.prev_month_button = ctk.CTkButton(self.header_frame, text="<", width=30, command=self.prev_month)
        self.prev_month_button.pack(side=ctk.LEFT, padx=10)

        self.month_year_label = ctk.CTkLabel(self.header_frame, text="", font=ctk.CTkFont(size=14, weight="bold"))
        self.month_year_label.pack(side=ctk.LEFT, expand=True)

        self.next_month_button = ctk.CTkButton(self.header_frame, text=">", width=30, command=self.next_month)
        self.next_month_button.pack(side=ctk.RIGHT, padx=10)

        self.days_frame = ctk.CTkFrame(self, corner_radius=0)
        self.days_frame.pack(fill=ctk.BOTH, expand=True, padx=10, pady=10)

        self.draw_calendar()

    def draw_calendar(self):
        # Clear previous widgets
        for widget in self.days_frame.winfo_children():
            widget.destroy()

        # Update month/year label
        self.month_year_label.configure(text=f"{calendar.month_name[self.month]} {self.year}")

        # Day headers
        days = ["Lun", "Mar", "Mer", "Jeu", "Ven", "Sam", "Dim"]
        for i, day in enumerate(days):
            label = ctk.CTkLabel(self.days_frame, text=day, font=ctk.CTkFont(size=12, weight="bold"))
            label.grid(row=0, column=i, padx=2, pady=2)

        # Day buttons
        month_days = self.cal.monthdayscalendar(self.year, self.month)
        for r, week in enumerate(month_days):
            for c, day in enumerate(week):
                if day != 0:
                    day_button = ctk.CTkButton(
                        self.days_frame,
                        text=str(day),
                        width=40,
                        height=30,
                        fg_color="transparent",
                        border_width=1,
                        command=lambda d=day: self.select_date(d)
                    )
                    day_button.grid(row=r + 1, column=c, padx=2, pady=2)

    def prev_month(self):
        self.month -= 1
        if self.month == 0:
            self.month = 12
            self.year -= 1
        self.draw_calendar()

    def next_month(self):
        self.month += 1
        if self.month == 13:
            self.month = 1
            self.year += 1
        self.draw_calendar()

    def select_date(self, day):
        self.selected_date = datetime(self.year, self.month, day)
        if self.entry_widget:
            self.entry_widget.delete(0, ctk.END)
            self.entry_widget.insert(0, self.selected_date.strftime("%d/%m/%Y"))
        self.destroy()