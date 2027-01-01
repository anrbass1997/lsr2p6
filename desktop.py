"""Optional local file picker for the active sheet."""
from pathlib import Path
from tkinter import Tk, filedialog, messagebox

from lsr2p6 import convert


def run():
    root = Tk()
    root.withdraw()
    try:
        src = filedialog.askopenfilename(title="Выберите ЛСР · активный лист",
                                         filetypes=[("Excel", "*.xlsx")])
        if not src:
            return
        keep = messagebox.askyesno("Состав плана", "Включать позиции без трудозатрат?")
        dst = filedialog.asksaveasfilename(title="Новый файл плана", defaultextension=".xlsx",
                                           initialfile=Path(src).stem + "_plan.xlsx",
                                           filetypes=[("Excel", "*.xlsx")])
        if not dst:
            return
        count, skipped, hours, stated = convert(src, dst, include_zero=keep)
        info = f"Операций: {count} · Пропущено: {skipped}\nРабочие: {hours[0]} ч\nМеханизаторы: {hours[1]} ч"
        if stated == hours:
            messagebox.showinfo("Итоги совпадают", info)
        else:
            reason = "Нет итогов для сверки" if stated is None else "Итоги расходятся"
            messagebox.showwarning(reason, info + "\nПроверьте лист Audit.")
    except Exception as exc:
        messagebox.showerror("Конвертация не выполнена", str(exc))
    finally:
        root.destroy()


if __name__ == "__main__":
    run()
