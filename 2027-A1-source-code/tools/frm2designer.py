"""Generates a WinForms Designer.cs file from the layout section of a VB6 .frm file.

Usage: python frm2designer.py <form.frm> <names.json> <output.Designer.cs>

The JSON file holds "namespace", "class" and "names" (VB6 control name -> C# field name).
Controls missing from "names" keep their VB6 name; those listed in "skip" are left out. Toolbars and image lists are skipped:
the toolbar belongs to the CrudForm base class.
"""

import json
import re
import sys

TWIPS_PER_PIXEL = 15
# VB6 SSTab hides inactive pages by moving their controls 75000 twips to the left.
HIDDEN_PAGE_OFFSET = 75000
TAB_HEADER_HEIGHT = 22
TAB_BORDER = 4
# .NET pads label text more than VB6 did, so right-aligned labels grow to the left.
LABEL_SLACK = 20

TYPES = {
    "Label": "Label",
    "TextBox": "TextBox",
    "ComboBox": "ComboBox",
    "CheckBox": "CheckBox",
    "CommandButton": "Button",
    "Frame": "GroupBox",
    "SSTab": "TabControl",
    "MSFlexGrid": "DataGridView",
    "OptionButton": "RadioButton",
    "DTPicker": "DateTimePicker",
    "PictureBox": "PictureBox",
    "TreeView": "TreeView",
    # The only VB6 ListBox in these screens has the check box style.
    "ListBox": "CheckedListBox",
}


def parse(text):
    """Returns the root node of the control tree described by the form header."""
    root = None
    stack = []
    property_depth = 0
    for line in text.split("Attribute VB_Name", 1)[0].splitlines():
        stripped = line.strip()
        if stripped.startswith("BeginProperty"):
            property_depth += 1
        elif stripped.startswith("EndProperty"):
            property_depth -= 1
        elif property_depth:
            continue
        elif stripped.startswith("Begin "):
            _, kind, name = stripped.split()[:3]
            node = {"kind": kind.split(".")[-1], "name": name, "props": {}, "children": []}
            if stack:
                stack[-1]["children"].append(node)
            else:
                root = node
            stack.append(node)
        elif stripped == "End" and stack:
            stack.pop()
        elif "=" in stripped and stack:
            key, value = stripped.split("=", 1)
            stack[-1]["props"][key.strip()] = value.strip()
    return root


def number(node, key, default=0):
    match = re.match(r"-?\d+", node["props"].get(key, ""))
    return int(match.group()) if match else default


def string(node, key):
    match = re.match(r'"(.*)"', node["props"].get(key, ""))
    return match.group(1).replace('""', '"') if match else ""


def pixels(twips):
    return round(twips / TWIPS_PER_PIXEL)


def room_on_the_left(node, siblings):
    """Pixels free between a control and its closest neighbour to the left on the same row."""
    left, top = number(node, "Left"), number(node, "Top")
    bottom = top + number(node, "Height")
    edges = [
        number(other, "Left") + number(other, "Width")
        for other in siblings
        if other is not node
        and number(other, "Top") < bottom
        and number(other, "Top") + number(other, "Height") > top
        and number(other, "Left") < left
    ]
    # Positions on a hidden SSTab page are all shifted by the same amount, so compare them as they are.
    origin = max(edges, default=left - LABEL_SLACK * TWIPS_PER_PIXEL if left < 0 else 0)
    return max(pixels(left - origin), 0)


def room_on_the_right(node, siblings):
    """Pixels free between a control and its closest neighbour to the right on the same row."""
    left, top = number(node, "Left"), number(node, "Top")
    right, bottom = left + number(node, "Width"), top + number(node, "Height")
    edges = [
        number(other, "Left")
        for other in siblings
        if other is not node
        and number(other, "Top") < bottom
        and number(other, "Top") + number(other, "Height") > top
        and number(other, "Left") > left
    ]
    return max(pixels(min(edges, default=right) - right), 0)


def quote(value):
    return json.dumps(value, ensure_ascii=False)


class Generator:
    def __init__(self, names, skip=()):
        self.names = names
        self.skip = set(skip)
        self.fields = []
        self.body = []

    def field(self, vb_name):
        return self.names.get(vb_name, vb_name)

    def add(self, node, parent, siblings, inside_tab_page=False):
        kind = node["kind"]
        if kind not in TYPES or node["name"] in self.skip:
            return
        vb_name = node["name"]
        if "Index" in node["props"]:
            # A VB6 control array: one field per element.
            vb_name = f"{vb_name}_{number(node, 'Index')}"
        name = self.field(vb_name)
        type_name = TYPES[kind]
        # Only a VB6 list box of style 1 has check boxes.
        if kind == "ListBox" and number(node, "Style") != 1:
            type_name = "ListBox"
        self.fields.append((type_name, name))

        left = number(node, "Left")
        if left < -30000:
            left += HIDDEN_PAGE_OFFSET
        x, y = pixels(left), pixels(number(node, "Top"))
        if inside_tab_page:
            # VB6 lets a control sit under the tab header; a TabPage does not.
            x, y = x - TAB_BORDER, max(y - TAB_HEADER_HEIGHT, 2)
        width, height = pixels(number(node, "Width")), pixels(number(node, "Height"))
        right_aligned = kind == "Label" and number(node, "Alignment") == 1
        if right_aligned:
            slack = min(LABEL_SLACK, max(x, 0), room_on_the_left(node, siblings))
            x, width = x - slack, width + slack
            width += min(LABEL_SLACK - slack, room_on_the_right(node, siblings))

        lines = [
            f"{name}.Name = {quote(name)};",
            f"{name}.Location = new Point({x}, {y});",
            f"{name}.Size = new Size({width}, {height});",
        ]
        if "TabIndex" in node["props"]:
            lines.append(f"{name}.TabIndex = {number(node, 'TabIndex')};")
        caption = string(node, "Caption")
        if kind in ("Label", "CheckBox", "CommandButton", "Frame", "OptionButton") and caption:
            lines.append(f"{name}.Text = {quote(caption)};")
        if right_aligned:
            lines.append(f"{name}.TextAlign = ContentAlignment.TopRight;")
        elif kind in ("Label", "CheckBox", "OptionButton"):
            lines.append(f"{name}.AutoSize = true;")
        if kind == "DTPicker":
            lines.append(f"{name}.Format = DateTimePickerFormat.Short;")
        if kind == "TextBox":
            if number(node, "MaxLength"):
                lines.append(f"{name}.MaxLength = {number(node, 'MaxLength')};")
            if height > 25 or "MultiLine" in node["props"]:
                lines.append(f"{name}.Multiline = true;")
        if kind == "ComboBox" and number(node, "Style") == 2:
            lines.append(f"{name}.DropDownStyle = ComboBoxStyle.DropDownList;")
        if kind == "TextBox" and number(node, "Alignment") == 1:
            lines.append(f"{name}.TextAlign = HorizontalAlignment.Right;")
        if node["props"].get("Visible", "").startswith("0"):
            lines.append(f"{name}.Visible = false;")
        self.body.append((name, type_name, lines, parent))

        if kind == "SSTab":
            self.add_pages(node, name)
        else:
            for child in node["children"]:
                self.add(child, name, node["children"])

    def add_pages(self, tab, name):
        by_name = {child["name"]: child for child in tab["children"]}
        pages = max(number(tab, "Tabs", 3), 1)
        for page in range(pages):
            page_name = f"{name}Page{page + 1}"
            self.fields.append(("TabPage", page_name))
            caption = string(tab, f"TabCaption({page})").split('"')[0]
            self.body.append((page_name, "TabPage", [
                f"{page_name}.Name = {quote(page_name)};",
                f"{page_name}.Text = {quote(caption)};",
                f"{page_name}.UseVisualStyleBackColor = true;",
            ], name))
            for index in range(number(tab, f"Tab({page}).ControlCount")):
                child_name = string(tab, f"Tab({page}).Control({index})").split("(")[0]
                if child_name in by_name:
                    on_page = [
                        by_name[n] for i in range(number(tab, f"Tab({page}).ControlCount"))
                        if (n := string(tab, f"Tab({page}).Control({i})").split("(")[0]) in by_name
                    ]
                    self.add(by_name[child_name], page_name, on_page, inside_tab_page=True)

    def render(self, namespace, class_name, form):
        out = [
            "// Generated by tools/frm2designer.py from the VB6 form layout.",
            f"namespace {namespace};",
            "",
            f"partial class {class_name}",
            "{",
            "    private void InitializeComponent()",
            "    {",
        ]
        out += [f"        {name} = new {type_name}();" for type_name, name in self.fields]
        out.append("        SuspendLayout();")
        for name, _, lines, _ in self.body:
            out.append("")
            out += [f"        {line}" for line in lines]
        out.append("")
        for name, type_name, _, parent in self.body:
            owner = f"{parent}." if parent else ""
            collection = "TabPages" if type_name == "TabPage" else "Controls"
            out.append(f"        {owner}{collection}.Add({name});")
        width = pixels(number(form, "ClientWidth"))
        height = pixels(number(form, "ClientHeight"))
        out += [
            "",
            "        AutoScaleDimensions = new SizeF(96F, 96F);",
            "        AutoScaleMode = AutoScaleMode.Dpi;",
            f"        ClientSize = new Size({width}, {height});",
            f"        Name = {quote(class_name)};",
            f"        Text = {quote(string(form, 'Caption'))};",
            "        ResumeLayout(false);",
            "        PerformLayout();",
            "    }",
            "",
        ]
        out += [f"    private {type_name} {name} = null!;" for type_name, name in self.fields]
        out += ["}", ""]
        return "\n".join(out)


def main(frm_path, names_path, output_path):
    with open(frm_path, encoding="cp1252") as handle:
        form = parse(handle.read())
    with open(names_path, encoding="utf-8") as handle:
        config = json.load(handle)
    generator = Generator(config["names"], config.get("skip", []))
    for child in form["children"]:
        generator.add(child, "", form["children"])
    with open(output_path, "w", encoding="utf-8-sig", newline="\r\n") as handle:
        handle.write(generator.render(config["namespace"], config["class"], form))


if __name__ == "__main__":
    main(*sys.argv[1:4])
