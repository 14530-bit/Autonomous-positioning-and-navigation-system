import os
import threading
import queue
import tkinter as tk
from tkinter import ttk, messagebox, PhotoImage

BASE_PATH = "/home/bruce-wayne/senior-project"
EXCEL_FILE = os.path.join(BASE_PATH, "list.xlsx")
MARKER_FILE = os.path.join(BASE_PATH, "navigator.png") 

# Column Indices
NAME_COL = 2   
ROOM_COL = 3   
INSTRUCTION_COL = 5

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Autonomous Positioning and Navigation System")
        self.geometry("1024x600")

        # Container
        self.container = ttk.Frame(self)
        self.container.place(x=0, y=0, width=1024, height=600)

        # State
        self.frames = {}
        self.data_cache = {}
        self.loader_q = queue.Queue()
        self.sheet_name = None
        self.last_query = ""
        self.current_bg = None 
        self.marker_img = None

        style = ttk.Style()
        style.configure('Stylish.TButton', relief='raised', borderwidth=4, padding=6)

        # Load Animation Marker
        if os.path.exists(MARKER_FILE):
            try:
                self.marker_img = PhotoImage(file=MARKER_FILE)
            except Exception as e:
                print(f"Error loading marker: {e}")
        else:
            print(f"Warning: Marker image not found at {MARKER_FILE}")

        # Initialize Pages
        for Page in (HomePage, DataPage):
            page = Page(parent=self.container, controller=self)
            self.frames[Page.__name__] = page
            page.place(x=0, y=0, width=1024, height=600)

        self.show_frame("HomePage")
        self.after(100, self._poll_loader_q)

        # Start Background Loader
        if os.path.isfile(EXCEL_FILE):
            self.load_xlsx_async(EXCEL_FILE)

    def show_frame(self, name):
        frame = self.frames[name]
        frame.tkraise()
        if hasattr(frame, "on_show"): frame.on_show()

    def load_xlsx_async(self, path):
        def worker(p):
            try:
                from openpyxl import load_workbook
                wb = load_workbook(filename=p, read_only=True, data_only=True)
                sname = wb.sheetnames[0]
                ws = wb[sname]
                clean_rows = []
                for row in ws.iter_rows(values_only=True):
                    # Convert to string immediately for speed
                    clean_rows.append(tuple(str(c).strip() if c is not None else "" for c in row))
                wb.close()
                self.loader_q.put(("data", sname, clean_rows))
            except Exception as e:
                self.loader_q.put(("error", str(e)))
        threading.Thread(target=worker, args=(path,), daemon=True).start()

    def _poll_loader_q(self):
        while not self.loader_q.empty():
            msg = self.loader_q.get_nowait()
            if msg[0] == "data":
                self.data_cache[msg[1]] = msg[2]
                self.sheet_name = msg[1]
            elif msg[0] == "error":
                messagebox.showerror("Load Error", msg[1])
        self.after(200, self._poll_loader_q)

class NavCanvas(tk.Canvas):
    def __init__(self, parent, width, height):
        super().__init__(parent, width=width, height=height, highlightthickness=0)
        self.bg_id = self.create_image(0, 0, anchor="nw")
        self.marker_id = None
        self.anim_job = None
        self.path_points = []
        self.current_idx = 0
        self.steps_per_segment = 20
        self.current_step = 0

    def set_background(self, img):
        # Force clear if img is None
        self.itemconfig(self.bg_id, image=img if img else "")
        self.stop_animation()

    def stop_animation(self):
        if self.anim_job:
            self.after_cancel(self.anim_job)
            self.anim_job = None
        if self.marker_id:
            self.delete(self.marker_id)
            self.marker_id = None

    def start_path(self, marker_img, points):
        self.stop_animation()
        if not points or not marker_img: return

        self.path_points = points
        self.current_idx = 0
        self.current_step = 0
        
        start_x, start_y = points[0]
        self.marker_id = self.create_image(start_x, start_y, image=marker_img, anchor="center")
        self._animate_step()

    def _animate_step(self):
        next_idx = self.current_idx + 1
        
        if next_idx >= len(self.path_points):
            self.current_idx = 0
            self.current_step = 0
            self.anim_job = self.after(1000, self._animate_step)
            return

        p1 = self.path_points[self.current_idx]
        p2 = self.path_points[next_idx]

        t = self.current_step / self.steps_per_segment
        new_x = p1[0] + (p2[0] - p1[0]) * t
        new_y = p1[1] + (p2[1] - p1[1]) * t

        self.coords(self.marker_id, new_x, new_y)
        
        self.current_step += 1
        if self.current_step > self.steps_per_segment:
            self.current_step = 0
            self.current_idx += 1

        self.anim_job = self.after(30, self._animate_step)


class HomePage(ttk.Frame):
    def __init__(self, parent, controller):
        super().__init__(parent)
        self.controller = controller
        center = ttk.Frame(self)
        center.place(x=100, y=100, width=700, height=400)
        
        ttk.Label(center, text="Academic Cluster 3", font=("Helvetica", 28)).place(x=235, y=50)
        
        search_frame = ttk.Frame(center)
        search_frame.place(x=180, y=150, width=600, height=40)
        
        self.entry = ttk.Entry(search_frame, font=("Helvetica", 20))
        self.entry.place(x=0, y=0, width=410, height=40)
        self.entry.bind("<Return>", self.go)
        
        ttk.Button(search_frame, text="Search", style='Stylish.TButton', command=self.go).place(x=420, y=0, width=80, height=40)
        ttk.Label(center, text="Search by Name or Room", font=("Helvetica", 15)).place(x=265, y=260)

    def on_show(self):
        self.entry.delete(0, tk.END)
        self.entry.focus_set()

    def go(self, event=None):
        q = self.entry.get().strip()
        if q:
            self.controller.last_query = q
            self.controller.show_frame("DataPage")


class DataPage(ttk.Frame):
    TIMEOUT_MS = 60000

    def __init__(self, parent, controller):
        super().__init__(parent)
        self.controller = controller
        
        top = ttk.Frame(self)
        top.place(x=920, y=0, width=80, height=40)
        ttk.Button(top, text="Back", style='Stylish.TButton', command=self.go_back).pack(fill="both")

        self.nav_display = NavCanvas(self, width=800, height=600)
        self.nav_display.place(x=0, y=0)

        self.txt_frame = ttk.Frame(self)
        self.txt_frame.place(x=770, y=90, width=250, height=500)
        self.result_lbl = ttk.Label(self.txt_frame, text="", anchor="nw", font=("Helvetica", 12), wraplength=240)
        self.result_lbl.pack(fill="both", expand=True)

        self.timer_id = None
        self.bind_all("<Any-KeyPress>", self.reset_timer)
        self.bind_all("<Any-ButtonPress>", self.reset_timer)

    def on_show(self):
        self.do_search(self.controller.last_query)
        self.reset_timer()

    def go_back(self):
        self.nav_display.stop_animation()
        if self.timer_id: self.after_cancel(self.timer_id)
        self.controller.show_frame("HomePage")

    def reset_timer(self, event=None):
        if self.timer_id: self.after_cancel(self.timer_id)
        self.timer_id = self.after(self.TIMEOUT_MS, self.go_back)

    def do_search(self, query):
        q = query.strip().lower()
        if not q: return

        rows = self.controller.data_cache.get(self.controller.sheet_name, [])
        data_rows = rows[1:] if rows else []

        def get_val(r, idx):
            return r[idx] if idx < len(r) else ""

        # Logic: If query starts with digit, assume Room Number search
        is_room_search = q and q[0].isdigit()

        target_rows = []

        for r in data_rows:
            name_val = get_val(r, NAME_COL).lower()
            room_val = get_val(r, ROOM_COL).lower()
            
            # Normalize for comparison
            norm_q = q.replace("/", "-")
            norm_room = room_val.replace("/", "-")

            if is_room_search:
                # Number mode: Exact Room match only
                if norm_room == norm_q:
                    target_rows.append(r)
            else:
                # Text mode: Name partial OR Room exact
                if (q in name_val) or (norm_room == norm_q):
                    target_rows.append(r)

        # If no data, clear image
        if not target_rows:
            self.result_lbl.config(text="No data found.")
            self.nav_display.set_background(None)
            return

        # Group rows by Room Number
        grouped_by_room = {}
        found_room_num = None

        for r in target_rows:
            room_val = get_val(r, ROOM_COL)
            if room_val not in grouped_by_room:
                grouped_by_room[room_val] = []
            grouped_by_room[room_val].append(r)
            
            if found_room_num is None and room_val in ROOM_IMAGES:
                found_room_num = room_val

        # Format Output
        display_blocks = []
        for room_num, r_list in grouped_by_room.items():
            people_info = []
            instruction = ""
            
            for r in r_list:
                # Person Info
                title = get_val(r, 1)
                name = get_val(r, NAME_COL)
                floor = get_val(r, 4)
                code = get_val(r, 0)
                
                line1 = f"{title} {name}".strip()
                line2 = f"Room {room_num}, Floor {floor} ({code})"
                people_info.append(f"{line1}\n{line2}")
                
                instruction = get_val(r, INSTRUCTION_COL)
            
            # Combine
            block_text = "\n--------\n".join(people_info)
            if instruction:
                block_text += f"\n\n{instruction}"
            
            display_blocks.append(block_text)

        self.result_lbl.config(text="\n\n====================\n\n".join(display_blocks))

        # Show Image
        if found_room_num and found_room_num in ROOM_IMAGES:
            img_path = os.path.join(BASE_PATH, ROOM_IMAGES[found_room_num])
            if os.path.exists(img_path):
                self.controller.current_bg = PhotoImage(file=img_path)
                self.nav_display.set_background(self.controller.current_bg)
                
                if found_room_num in NAVIGATION_PATHS:
                    points = NAVIGATION_PATHS[found_room_num]
                    self.nav_display.start_path(self.controller.marker_img, points)
                else:
                    self.nav_display.stop_animation()
            else:
                self.nav_display.set_background(None)
        else:
            self.nav_display.set_background(None)

ROOM_IMAGES = {
    "109": "109.png", "204": "204.png", "205": "205.png", "206": "206.png",
    "207": "207.png", "208": "208.png", "210": "210.png", "212": "212.png",
    "213": "213.png", "214": "214.png", "215": "215.png", "217": "217.png",
    "219": "219.png", "220": "220.png", "221": "221.png", "222": "222.png",
    "223": "223.png", "224": "224.png", "303": "303.png", "304/1": "304_1.png",
    "304/2": "304_2.png", "305": "305.png", "306": "306.png", "309": "309.png",
    "310": "310.png", "311": "311.png", "313": "313.png", "314": "314.png",
    "316": "316.png", "317": "317.png", "318": "318.png", "319": "319.png",
    "320": "320.png", "321": "321.png", "322": "322.png", "403": "403.png",
    "404": "404.png", "405": "405.png", "406": "406.png", "407": "407.png",
    "408": "408.png", "409": "409.png", "412": "412.png", "413": "413.png",
    "414": "414.png", "415": "415.png", "416": "416.png", "417": "417.png",
    "418": "418.png", "503": "503.png", "504": "504.png", "505": "505.png",
    "506": "506.png", "507": "507.png", "508": "508.png", "509": "509.png",
    "511": "511.png", "512": "512.png", "514": "514.png", "516": "516.png",
    "517": "517.png", "518": "518.png", "520": "520.png", "522": "522.png",
    "524": "524.png", "525": "525.png", "526": "526.png", "527": "527.png",
    "528": "528.png", "529": "529.png", "530": "530.png", "531": "531.png",
    "532": "532.png", "533": "533.png", "534": "534.png", "519": "519.png",
    "521": "521.png",
}

NAVIGATION_PATHS = {
    "109": [(315, 432), (225, 432), (225, 470), (160, 470)],
    "204": [(315, 432), (120, 432), (120, 460), (100, 460)],
    "205": [(315, 432), (115, 432), (115, 400), (135, 400)],
    "206": [(315, 432), (120, 432), (105, 425), (80, 425)],
    "207": [(315, 432), (115, 432), (115, 250), (135, 250)],
    "208": [(315, 432), (115, 432), (115, 310), (95, 310)],
    "210": [(315, 432), (115, 432), (115, 150), (95, 150)],
    "212": [(315, 432), (235, 432), (235, 120), (435, 120)],
    "213": [(315, 432), (630, 432), (630, 120), (520, 120)],
    "214": [(315, 432), (630, 432), (630, 130), (660, 130)],
    "215": [(315, 432), (630, 432), (630, 180), (660, 180)],
    "217": [(315, 432), (630, 432), (630, 220), (660, 220)],
    "219": [(315, 432), (630, 432), (630, 300), (660, 300)],
    "220": [(315, 432), (630, 432), (630, 340), (660, 340)],
    "221": [(315, 432), (630, 432), (630, 390), (660, 390)],
    "222": [(315, 432), (500, 432), (630, 432), (660, 432)],
    "223": [(315, 432), (500, 432), (640, 432), (640, 472)],
    "224": [(315, 432), (380, 432), (415, 432), (415, 452)],
    "303":   [(315, 432), (220, 432), (220, 395), (60, 395), (60, 450)],
    "304/1": [(315, 432), (225, 432), (225, 395), (160, 395)],
    "304/2": [(315, 432), (215, 432), (215, 395), (100, 395), (100, 375)],
    "305":   [(315, 432), (260, 432), (260, 330), (220, 330)],
    "306":   [(315, 442), (240, 442), (240, 210), (160, 210), (130, 150)],
    "309":   [(315, 432), (240, 432), (240, 120), (510, 120)],
    "310":   [(315, 432), (240, 432), (240, 120), (435, 120)],
    "311":   [(315, 432), (640, 432), (640, 130), (690, 130), (690, 100)],
    "313":   [(315, 432), (640, 432), (640, 180), (660, 180)],
    "314":   [(315, 432), (640, 432), (640, 220), (660, 220)],
    "316":   [(315, 432), (630, 432), (630, 300), (660, 300)],
    "317":   [(315, 432), (630, 432), (630, 340), (660, 340)],
    "318":   [(315, 432), (630, 432), (630, 390), (660, 390)],
    "319":   [(315, 432), (500, 432), (630, 432), (660, 432)],
    "320":   [(315, 432), (500, 432), (640, 432), (640, 472)],
    "321":   [(315, 432), (500, 432), (580, 432), (580, 472)],
    "322":   [(315, 432), (380, 432), (415, 432), (415, 452)],
    "403": [(315, 432), (605, 432), (605, 370), (630, 370)],
    "404": [(315, 432), (480, 432), (550, 432), (620, 432)],
    "405": [(315, 432), (480, 432), (590, 432), (590, 472)],
    "406": [(315, 432), (480, 432), (560, 432), (560, 472)],
    "407": [(315, 432), (420, 432), (490, 432), (490, 472)],
    "408": [(315, 432), (400, 432), (460, 432), (460, 472)],
    "409": [(315, 432), (360, 432), (405, 432), (405, 452)],
    "412": [(315, 432), (180, 432), (180, 450), (100, 450)],
    "413": [(315, 432), (150, 432), (150, 340), (165, 340)],
    "414": [(315, 432), (180, 432), (180, 450), (85, 450), (85, 430)],
    "415": [(315, 432), (140, 432), (140, 300), (165, 300)],
    "416": [(315, 432), (150, 432), (150, 330), (115, 330)],
    "417": [(315, 432), (140, 432), (140, 230), (85, 230)],
    "418": [(315, 432), (150, 432), (150, 135), (85, 135)],
    "503": [(315, 432), (605, 432), (605, 370), (630, 370)],
    "504": [(315, 432), (480, 432), (550, 432), (620, 432)],
    "505": [(315, 432), (480, 432), (590, 432), (590, 472)],
    "506": [(315, 432), (480, 432), (560, 432), (560, 472)],
    "507": [(315, 432), (420, 432), (490, 432), (490, 472)],
    "508": [(315, 432), (400, 432), (460, 432), (460, 472)],
    "509": [(315, 432), (360, 432), (405, 432), (405, 452)],
    "511": [(315, 432), (180, 432), (180, 340), (200, 340)],
    "512": [(315, 432), (105, 432), (105, 400)],
    "514": [(315, 432), (190, 432), (190, 280), (170, 280)],
    "516": [(315, 432), (190, 432), (190, 250), (170, 250)],
    "517": [(315, 432), (190, 432), (190, 240), (210, 240)],
    "518": [(315, 432), (80, 432), (80, 530), (65, 530)],
    "519": [(315, 432), (80, 432), (80, 530), (95, 530)],
    "520": [(315, 432), (80, 432), (80, 470), (65, 470)],
    "521": [(315, 432), (80, 432), (80, 490), (95, 490)],
    "522": [(315, 432), (80, 432), (80, 440), (65, 440)],
    "524": [(315, 432), (80, 432), (80, 355), (55, 355)],
    "525": [(315, 432), (80, 432), (80, 280), (95, 280)],
    "526": [(315, 432), (80, 432), (80, 320), (55, 320)],
    "527": [(315, 432), (80, 432), (80, 200), (95, 200)],
    "528": [(315, 432), (80, 432), (80, 255), (55, 255)],
    "529": [(315, 432), (80, 432), (80, 80), (95, 80)],
    "530": [(315, 432), (80, 432), (80, 210), (55, 210)],
    "531": [(315, 432), (80, 432), (80, 40), (95, 40)],
    "532": [(315, 432), (80, 432), (80, 130), (55, 130)],
    "533": [(315, 432), (80, 432), (80, 100), (55, 100)],
    "534": [(315, 432), (80, 432), (80, 40), (55, 40)],
}

app = App()
app.mainloop()