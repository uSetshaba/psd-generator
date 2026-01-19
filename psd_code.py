import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import xlwings as xw
import ctypes
import os
def generate_psd():
    try:
        wb = xw.Book.caller()
        sheet = wb.sheets[0]
    except:
        ctypes.windll.user32.MessageBoxW(0, "Run this macro from Excel!", "Error", 1)
        return

    # ---------------------------------------------------------
    # DETECT MERGED YELLOW SAMPLE HEADERS (ONLY TOP-LEFT CELL)
    # ---------------------------------------------------------
    headers = []
    used = sheet.used_range
    max_r = used.rows.count
    max_c = used.columns.count

    for r in range(1, max_r + 1):
        for c in range(1, max_c + 1):

            cell = sheet.cells(r, c)
            if cell.color == (255, 255, 0):

                # Only accept the *top-left* cell of the merge group
                merge = cell.merge_area
                top_left = merge[0]

                if cell.row == top_left.row and cell.column == top_left.column:
                    headers.append((cell.row, cell.column))

    if not headers:
        ctypes.windll.user32.MessageBoxW(0, "No yellow headers found.", "Error", 1)
        return

    # ---------------------------------------------------------
    # READ PSD DATA FOR EACH SAMPLE
    # ---------------------------------------------------------
    psd_data = {}

    for (hr, hc) in headers:
        header_cell = sheet.cells(hr, hc)
        sample_name = str(header_cell.value).strip()

        # Find where the actual table starts (look for 'Size (µm)')
        table_row = None
        for r in range(hr, hr + 20):  # search downward
            if str(sheet.cells(r, hc).value).strip().lower().replace(" ", "") in [
                "size(µm)", "size(um)", "size"
            ]:
                table_row = r
                break

        if table_row is None:
            continue  # skip broken sample

        # Identify columns inside this sample block
        size_col = hc
        passing_col = size_col + 4  # always 4 columns right

        # Read down until blank size encountered
        sizes_raw = []
        passing_raw = []

        row = table_row + 1
        while True:
            size_val = sheet.cells(row, size_col).value
            pass_val = sheet.cells(row, passing_col).value

            # Stop at empty row
            if size_val in [None, ""] or str(size_val).strip() == "":
                break

            sizes_raw.append(size_val)
            passing_raw.append(pass_val)
            row += 1

        # Convert comma decimals
        try:
            sizes = [float(str(x).replace(",", ".")) for x in sizes_raw]
            passing = [float(str(x).replace(",", ".")) for x in passing_raw]
        except:
            ctypes.windll.user32.MessageBoxW(
                0, f"Invalid number format in sample {sample_name}", "Error", 1
            )
            continue

        # Store
        psd_data[sample_name] = {
            "sizes": sizes,
            "passing": passing
        }

    if not psd_data:
        ctypes.windll.user32.MessageBoxW(0, "No valid data to plot.", "Error", 1)
        return

    # ---------------------------------------------------------
    # CALCULATE D-VALUES
    # ---------------------------------------------------------
    def get_D_value(sizes, passing, value):
        if len(sizes) == 0:
            return np.nan
        return np.interp(value, passing[::-1], sizes[::-1])

    table_data = []
    for name, data in psd_data.items():
        s = data["sizes"]
        p = data["passing"]
        table_data.append([
            name,
            f"{get_D_value(s, p, 10):.2f}",
            f"{get_D_value(s, p, 50):.2f}",
            f"{get_D_value(s, p, 80):.2f}",
            f"{get_D_value(s, p, 100):.2f}",
        ])

    # ---------------------------------------------------------
    # PLOT GRAPH + TABLE
    # ---------------------------------------------------------
    plt.rcParams.update({
        "font.size": 12,
        "axes.titlesize": 14,
        "axes.labelsize": 12
    })

    fig, (ax_plot, ax_table) = plt.subplots(
        2, 1, figsize=(12, 10),
        gridspec_kw={"height_ratios": [3, 1]}
    )

    # Plot samples
    for name, d in psd_data.items():
        ax_plot.plot(d["sizes"], d["passing"], marker="o", linewidth=2, markersize=5, label=name)

    ax_plot.set_xscale("log")
    ax_plot.set_xlabel("Particle Size (µm)")
    ax_plot.set_ylabel("% Passing")
    ax_plot.set_title("Particle Size Distribution (PSD)")
    ax_plot.grid(True, which="both", ls="--", alpha=0.4)
    ax_plot.set_ylim(0, 105)
    ax_plot.legend()

    # Table
    ax_table.axis("off")
    t = ax_table.table(
        cellText=table_data,
        colLabels=["Sample", "D10", "D50", "D80", "D100"],
        loc="center",
        cellLoc="center"
    )
    t.auto_set_font_size(False)
    t.set_fontsize(12)

    # Save & Insert
    folder = os.path.dirname(wb.fullname)
    path = os.path.join(folder, "psd_chart.png")
    plt.tight_layout()
    plt.savefig(path, dpi=300)
    plt.close()

    for pic in sheet.pictures:
        if pic.name == "PSD_Chart":
            pic.delete()

    sheet.pictures.add(path, name="PSD_Chart",
                       left=sheet.range("L4").left,
                       top=sheet.range("L4").top)

    ctypes.windll.user32.MessageBoxW(0, "PSD Chart generated successfully!", "Success", 0)
def main():
    print("Python connected to Excel. Generating PSD...")
    generate_psd()
    print("PSD generation complete.")
