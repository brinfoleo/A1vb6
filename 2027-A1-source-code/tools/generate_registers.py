"""Generates the Designer.cs files of the simple registers. Controls keep their VB6 names,
because a control named after a column is what binds it to the database.

Usage: python generate_registers.py <folder with the .frm files>
"""

import json
import pathlib
import sys

from frm2designer import Generator, parse

tools = pathlib.Path(__file__).parent
output = tools.parent / "src" / "A1.Desktop" / "Registers"
for vb_name, class_name in json.loads((tools / "registers.json").read_text("utf-8")).items():
    form = parse((pathlib.Path(sys.argv[1]) / f"{vb_name}.frm").read_text("cp1252"))
    generator = Generator({})
    for child in form["children"]:
        generator.add(child, "", form["children"])
    code = generator.render("A1.Desktop.Registers", class_name, form)
    (output / f"{class_name}.Designer.cs").write_text(code, "utf-8-sig", newline="\r\n")
