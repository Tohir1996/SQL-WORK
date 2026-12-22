import tkinter as tk
import random
import os
import pyautogui
import time
import sys
import ctypes

# 1. Исправление для работы с несколькими мониторами и разным масштабом (DPI)
try:
    ctypes.windll.shcore.SetProcessDpiAwareness(1)
except Exception:
    ctypes.windll.user32.SetProcessDPIAware()


def resource_path(relative_path):
    try:
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.abspath(".")
    return os.path.join(base_path, relative_path)


class DesktopPet:
    def __init__(self):
        # Проверка на единственную копию
        self.lock_file = os.path.join(os.getenv('TEMP'), 'pet_unique_lock.lock')
        if os.path.exists(self.lock_file):
            try:
                os.remove(self.lock_file)
            except:
                sys.exit()
        open(self.lock_file, 'w').close()

        self.window = tk.Tk()
        self.impath = resource_path('gif')

        # 2. Получаем точные границы всего рабочего стола (все мониторы)
        # SM_XVIRTUALSCREEN = 76 (левая граница)
        # SM_YVIRTUALSCREEN = 77 (верхняя граница)
        # SM_CXVIRTUALSCREEN = 78 (общая ширина)
        # SM_CYVIRTUALSCREEN = 79 (общая высота)
        self.screen_x_start = ctypes.windll.user32.GetSystemMetrics(76)
        self.screen_y_start = ctypes.windll.user32.GetSystemMetrics(77)
        self.screen_total_width = ctypes.windll.user32.GetSystemMetrics(78)
        self.screen_total_height = ctypes.windll.user32.GetSystemMetrics(79)

        # Правая граница = левый старт + общая ширина
        self.screen_x_end = self.screen_x_start + self.screen_total_width

        self.cycle = 0
        self.check = 1
        self.x = self.screen_x_start + (self.screen_total_width // 2)
        self.y = self.screen_y_start + (self.screen_total_height - 200)

        self.last_activity_time = time.time()
        self.walk_start_time = 0
        self.last_mouse_pos = pyautogui.position()
        self._drag_data = {"x": 0, "y": 0}

        # Загрузка анимаций
        self.idle = self.load_gif('idle.gif')
        self.walk_left = self.load_gif('walk_left.gif')
        self.walk_right = self.load_gif('walk_right.gif')
        self.idle_to_sleep = self.load_gif('idle_to_sleep.gif')
        self.sleep = self.load_gif('sleep.gif')

        self.window.overrideredirect(True)
        self.window.attributes('-topmost', True)
        self.window.wm_attributes('-transparentcolor', 'black')
        self.label = tk.Label(self.window, bd=0, bg='black')
        self.label.pack()

        self.menu = tk.Menu(self.window, tearoff=0)
        self.menu.add_command(label="Убрать питомца", command=self.quit_pet)
        self.label.bind("<Button-3>", lambda e: self.menu.post(e.x_root, e.y_root))
        self.label.bind("<Button-1>", self.on_click_start)
        self.label.bind("<B1-Motion>", self.on_drag)
        self.label.bind("<ButtonRelease-1>", self.on_click_release)

        self.update()
        self.window.mainloop()

    def load_gif(self, filename):
        frames = []
        path = os.path.join(self.impath, filename)
        for i in range(100):
            try:
                frames.append(tk.PhotoImage(file=path, format=f'gif -index {i}'))
            except:
                break
        return frames if frames else [tk.PhotoImage()]

    def quit_pet(self):
        if os.path.exists(self.lock_file):
            try:
                os.remove(self.lock_file)
            except:
                pass
        self.window.destroy()
        sys.exit()

    def on_click_start(self, event):
        self._drag_data["x"] = event.x
        self._drag_data["y"] = event.y
        self.walk_start_time = 0

    def on_drag(self, event):
        deltax = event.x - self._drag_data["x"]
        deltay = event.y - self._drag_data["y"]
        self.x = self.window.winfo_x() + deltax
        self.y = self.window.winfo_y() + deltay

        # Ограничение по всем мониторам
        self.x = max(self.screen_x_start, min(self.x, self.screen_x_end - 100))
        self.y = max(self.screen_y_start, min(self.y, self.screen_y_start + self.screen_total_height - 100))

        self.window.geometry(f"+{self.x}+{self.y}")
        self.last_activity_time = time.time()
        self.check = 1

    def on_click_release(self, event):
        self.walk_start_time = time.time()
        self.check = random.choice([2, 3])
        self.cycle = 0

    def update(self):
        now = time.time()
        current_pos = pyautogui.position()

        if current_pos != self.last_mouse_pos:
            self.last_mouse_pos = current_pos
            self.last_activity_time = now
            if self.check in [4, 5]: self.check = 1

        if now - self.last_activity_time > 15 and self.check not in [4, 5]:
            self.check = 4
            self.cycle = 0

        # Выбор анимации
        if self.check == 1:
            anim = self.idle
        elif self.check == 2:
            anim = self.walk_left
        elif self.check == 3:
            anim = self.walk_right
        elif self.check == 4:
            anim = self.idle_to_sleep
        elif self.check == 5:
            anim = self.sleep
        else:
            anim = self.idle

        self.cycle = self.cycle % len(anim)
        self.frame = anim[self.cycle]
        self.cycle = (self.cycle + 1) % len(anim)

        # 3. Движение с учетом границ всех мониторов
        if self.check == 2:  # Влево
            self.x -= 3
            if self.x <= self.screen_x_start:
                self.check = 3
        elif self.check == 3:  # Вправо
            self.x += 3
            if self.x >= self.screen_x_end - 100:
                self.check = 2

        if self.check in [2, 3] and self.walk_start_time > 0:
            if now - self.walk_start_time > 10:
                self.check = 1
                self.walk_start_time = 0
        elif self.check == 4 and self.cycle == 0:
            self.check = 5

        self.window.geometry(f'+{self.x}+{self.y}')
        self.label.configure(image=self.frame)
        self.window.after(100, self.update)


if __name__ == "__main__":
    DesktopPet()
