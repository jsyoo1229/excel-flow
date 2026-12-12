"""Windows display and export smoke test using the bundled fictional orders."""
from unittest.mock import patch
from PIL import ImageGrab
from openpyxl import load_workbook

with patch("tkinter.Tk.mainloop"):
    import gui

root = gui.root
root.update()
gui.selector.current(1)
gui.selector.event_generate("<<ComboboxSelected>>")
gui.folder_path.set("samples/ko")
gui.output_path.set("orders.xlsx")
root.update()
assert gui.clean_button.cget("text") == "CSV 정리하기"
assert gui.clean_button.winfo_ismapped()
x, y = root.winfo_rootx(), root.winfo_rooty()
assert gui.clean_button.winfo_rooty() + gui.clean_button.winfo_height() <= y + root.winfo_height()
ImageGrab.grab((x, y, x + root.winfo_width(), y + root.winfo_height())).save("korean.png")
with patch.object(gui.messagebox, "showinfo") as info, patch.object(gui.messagebox, "showerror") as error:
    gui.clean_button.invoke()
    error.assert_not_called()
    info.assert_called_once()
sheet = load_workbook("orders.xlsx").active
assert sheet.title == "정리 결과"
assert sorted(row[2] for row in list(sheet.values)[1:]) == [3000, 12000]
gui.orders.set(True)
gui.folder_path.set("samples/orders")
gui.output_path.set("combined.xlsx")
with patch.object(gui.messagebox, "showinfo"), patch.object(gui.messagebox, "showerror") as error:
    gui.clean_button.invoke()
    error.assert_not_called()
rows = list(load_workbook("combined.xlsx").active.values)
assert len(rows) == 3
assert {row[1] for row in rows[1:]} == {"00001", "00002"}
root.destroy()
