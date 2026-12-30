import click
from pathlib import Path
from tkinter import Tk, filedialog, messagebox
import traceback
import parser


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
        parser.parse_wd_excel(filepath, output)
    except Exception as e:
        details = traceback.format_exc()
        print(details)
        messagebox.showerror("Conversion failed", str(e))
    else:
        messagebox.showinfo("Done", f"Saved to {output}\nNow import it into your calendar.")

    


if __name__ == '__main__':
    main()