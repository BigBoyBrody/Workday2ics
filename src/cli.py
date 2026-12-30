import click
from pathlib import Path
from tkinter import Tk, filedialog, messagebox
import traceback
import parser
import sys


@click.command()
@click.argument('filepath', required=False, type=click.Path(exists=True))
def main(filepath):
    root = Tk()
    root.withdraw()  # hide the empty tkinter root window

    if not filepath:
        filepath = filedialog.askopenfilename(
            title="Select Workday export",
            filetypes=[("Excel files", "*.xlsx")]
        )

    if not filepath: click.echo("No file selected."); return

    downloads = Path.home() / "Downloads"
    out_dir = downloads if downloads.is_dir() else Path(filepath).parent
    output = out_dir / "schedule.ics"

    click.echo(f"Using file: {filepath}")



    try:

        if getattr(sys, "frozen", False):
            baseDir = Path(sys._MEIPASS)
        else:
            baseDir = Path(__file__).resolve().parent.parent
        
        parser.parseFromCli(filepath, output,baseDir)
    except Exception as e:
        details = traceback.format_exc()
        print(details)
        messagebox.showerror("Conversion failed", str(e))
    else:
        messagebox.showinfo("Done", f"Saved to {output}\nNow import it into your calendar.")

    


if __name__ == '__main__':
    main()