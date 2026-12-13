
import pyautogui
import pyperclip
import time
import os
import re
import cv2
import numpy as np
import threading

from datetime import datetime


# ==========================================
# SETTINGS
# ==========================================

pyautogui.FAILSAFE = True
pyautogui.PAUSE = 0.8

folder_path = r"D:\Social Eagle\WEEK 1\Day3"
os.makedirs(folder_path, exist_ok=True)

now = datetime.now()

today = now.strftime("%Y-%m-%d")
date_time = now.strftime("%Y-%m-%d %H:%M:%S")

excel_path = os.path.join(
    folder_path,
    f"daily_report_{today}.xlsx"
)

screenshot_path = os.path.join(
    folder_path,
    f"daily_report_{today}.png"
)

video_path = os.path.join(
    folder_path,
    f"daily_report_recording_{today}.mp4"
)


# ==========================================
# SCREEN RECORDING FUNCTION
# ==========================================

class ScreenRecorder:

    def __init__(self, output_path):
        self.output_path = output_path
        self.stop_event = threading.Event()
        self.thread = None
        self.start_time = None
        self.writer = None

    def record(self):

        fps = 8
        max_duration = 60

        first_frame = pyautogui.screenshot()
        frame = cv2.cvtColor(
            np.array(first_frame),
            cv2.COLOR_RGB2BGR
        )

        height, width, _ = frame.shape

        fourcc = cv2.VideoWriter_fourcc(*"mp4v")

        self.writer = cv2.VideoWriter(
            self.output_path,
            fourcc,
            fps,
            (width, height)
        )

        if not self.writer.isOpened():
            raise Exception("Unable to start screen recording.")

        self.start_time = time.time()

        while not self.stop_event.is_set():

            elapsed = time.time() - self.start_time

            if elapsed >= max_duration:
                break

            screenshot = pyautogui.screenshot()

            frame = cv2.cvtColor(
                np.array(screenshot),
                cv2.COLOR_RGB2BGR
            )

            self.writer.write(frame)

            time.sleep(1 / fps)

        self.writer.release()

    def start(self):

        self.thread = threading.Thread(
            target=self.record,
            daemon=True
        )

        self.thread.start()

        time.sleep(2)

    def finish(self):

        if self.thread is None:
            return

        # Ensure recording is at least 35 seconds
        elapsed = time.time() - self.start_time

        if elapsed < 35:
            time.sleep(35 - elapsed)

        self.stop_event.set()
        self.thread.join()


# ==========================================
# START SCREEN RECORDING
# ==========================================

print("Starting screen recording...")

recorder = ScreenRecorder(video_path)
recorder.start()


try:

    # ======================================
    # STEP 1: OPEN CHROME
    # ======================================

    print("Opening Chrome...")

    pyautogui.hotkey("win", "r")
    time.sleep(2)

    pyautogui.write("chrome", interval=0.15)
    pyautogui.press("enter")

    time.sleep(8)

    pyautogui.hotkey("win", "up")
    time.sleep(3)


    # ======================================
    # STEP 2: OPEN WEATHER WEBSITE
    # ======================================

    print("Opening Chennai weather information...")

    pyautogui.hotkey("ctrl", "l")

    pyautogui.write(
        "https://www.google.com/search?q=weather+in+Chennai",
        interval=0.04
    )

    pyautogui.press("enter")

    time.sleep(10)


    # ======================================
    # STEP 3: COPY WEBSITE INFORMATION
    # ======================================

    print("Copying weather information...")

    pyautogui.click(700, 400)
    time.sleep(1)

    pyautogui.hotkey("ctrl", "a")
    time.sleep(1)

    pyautogui.hotkey("ctrl", "c")
    time.sleep(3)

    page_text = pyperclip.paste()

    if not page_text.strip():
        raise Exception(
            "Unable to copy webpage information."
        )

    # Extract temperature
    temperature = re.search(
        r"-?\d{1,2}\s?°\s?[CF]",
        page_text
    )

    if temperature:
        fetched_data = (
            "Chennai Weather: " + temperature.group(0)
        )
    else:
        cleaned_text = " ".join(page_text.split())

        fetched_data = (
            "Weather Information: " + cleaned_text[:200]
        )

    print("Fetched Information:", fetched_data)


    # ======================================
    # STEP 4: PREPARE EXCEL DATA
    # ======================================

    comment = (
        "Weather information recorded "
        "for the daily status report."
    )

    report_data = (
        "Date & Time\tFetched Information\tComment\n"
        f"{date_time}\t{fetched_data}\t{comment}"
    )


    # ======================================
    # STEP 5: OPEN MICROSOFT EXCEL
    # ======================================

    print("Opening Microsoft Excel...")

    pyautogui.hotkey("win", "r")
    time.sleep(2)

    pyautogui.write("excel", interval=0.15)
    pyautogui.press("enter")

    time.sleep(12)

    # Create a new workbook
    pyautogui.hotkey("ctrl", "n")
    time.sleep(5)


    # ======================================
    # STEP 6: ENTER DATA INTO EXCEL
    # ======================================

    print("Entering report data into Excel...")

    pyperclip.copy(report_data)

    pyautogui.hotkey("ctrl", "home")
    time.sleep(1)

    pyautogui.hotkey("ctrl", "v")
    time.sleep(4)

    # Auto-fit column widths
    pyautogui.hotkey("ctrl", "a")

    pyautogui.hotkey("alt", "h")
    pyautogui.press("o")
    pyautogui.press("i")

    time.sleep(3)


    # ======================================
    # STEP 7: SAVE EXCEL FILE
    # ======================================

    print("Saving Excel report...")

    pyautogui.press("f12")
    time.sleep(5)

    # Enter the complete file path
    pyperclip.copy(excel_path)

    pyautogui.hotkey("ctrl", "a")
    pyautogui.hotkey("ctrl", "v")

    pyautogui.press("enter")
    time.sleep(7)

    # Handle possible format confirmation
    pyautogui.press("enter")
    time.sleep(3)


    # ======================================
    # STEP 8: TAKE EXCEL SCREENSHOT
    # ======================================

    print("Taking screenshot of final Excel sheet...")

    pyautogui.hotkey("win", "up")
    time.sleep(3)

    screenshot = pyautogui.screenshot()

    screenshot.save(screenshot_path)

    print("Excel screenshot saved successfully.")


finally:

    # ======================================
    # STEP 9: STOP SCREEN RECORDING
    # ======================================

    print("Finalizing screen recording...")

    recorder.finish()

    print("Screen recording saved.")


# ==========================================
# STEP 10: COMPLETION
# ==========================================

print("\n====================================")
print("DAILY REPORT AUTOMATION COMPLETED")
print("====================================")

print("\nExcel File:")
print(excel_path)

print("\nScreenshot:")
print(screenshot_path)

print("\nScreen Recording:")
print(video_path)

print("\nAll deliverables saved successfully!")
