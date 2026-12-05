#!/usr/bin/env python3
"""Package yi.aff + yi.dic into a LibreOffice dictionary extension (.oxt).

Usage:
    python3 build_oxt.py                      # yi.aff + yi.dic -> yiddish-dictionary.oxt
    python3 build_oxt.py --version 1.0.1      # bump the version when re-installing an update
    python3 build_oxt.py --locales "yi-US yi" # change the locale(s) the dictionary registers for

Install: double-click the .oxt (or Tools > Extension Manager > Add), then restart LibreOffice.
"""
import argparse
import xml.dom.minidom
import zipfile
from pathlib import Path

p = argparse.ArgumentParser()
p.add_argument("--aff", default="yi.aff")
p.add_argument("--dic", default="yi.dic")
p.add_argument("--out", default="yiddish-dictionary.oxt")
p.add_argument("--version", default="1.0.0")
p.add_argument("--locales", default="yi-US yi",
               help="space-separated locale codes, e.g. 'yi-US yi'")
p.add_argument("--name", default="Yiddish Spelling Dictionary")
p.add_argument("--id", default="org.example.yiddish.dictionary",
               help="unique extension identifier")
args = p.parse_args()

for path in (args.aff, args.dic):
    if not Path(path).is_file():
        raise SystemExit(f"missing file: {path}")

DICT_NAME = "yi"  # the .aff/.dic names inside the package

dictionaries_xcu = f"""<?xml version="1.0" encoding="UTF-8"?>
<oor:component-data xmlns:oor="http://openoffice.org/2001/registry"
                    xmlns:xs="http://www.w3.org/2001/XMLSchema"
                    oor:name="Linguistic" oor:package="org.openoffice.Office">
  <node oor:name="ServiceManager">
    <node oor:name="Dictionaries">
      <node oor:name="HunSpellDic_{DICT_NAME}" oor:op="fuse">
        <prop oor:name="Locations" oor:type="oor:string-list">
          <value>%origin%/{DICT_NAME}.aff %origin%/{DICT_NAME}.dic</value>
        </prop>
        <prop oor:name="Format" oor:type="xs:string">
          <value>DICT_SPELL</value>
        </prop>
        <prop oor:name="Locales" oor:type="oor:string-list">
          <value>{args.locales}</value>
        </prop>
      </node>
    </node>
  </node>
</oor:component-data>
"""

description_xml = f"""<?xml version="1.0" encoding="UTF-8"?>
<description xmlns="http://openoffice.org/extensions/description/2006"
             xmlns:d="http://openoffice.org/extensions/description/2006"
             xmlns:xlink="http://www.w3.org/1999/xlink">
  <identifier value="{args.id}"/>
  <version value="{args.version}"/>
  <display-name>
    <name lang="en">{args.name}</name>
  </display-name>
  <dependencies>
    <d:OpenOffice.org-minimal-version value="3.0" d:name="OpenOffice.org 3.0"/>
  </dependencies>
</description>
"""

manifest_xml = """<?xml version="1.0" encoding="UTF-8"?>
<manifest:manifest xmlns:manifest="http://openoffice.org/2001/manifest">
  <manifest:file-entry manifest:full-path="dictionaries.xcu"
                       manifest:media-type="application/vnd.sun.star.configuration-data"/>
</manifest:manifest>
"""

# make sure the generated XML is well-formed before packaging
for label, text in (("dictionaries.xcu", dictionaries_xcu),
                    ("description.xml", description_xml),
                    ("manifest.xml", manifest_xml)):
    xml.dom.minidom.parseString(text.encode("utf-8"))

with zipfile.ZipFile(args.out, "w", zipfile.ZIP_DEFLATED) as z:
    z.writestr("META-INF/manifest.xml", manifest_xml)
    z.writestr("description.xml", description_xml)
    z.writestr("dictionaries.xcu", dictionaries_xcu)
    z.write(args.aff, f"{DICT_NAME}.aff")
    z.write(args.dic, f"{DICT_NAME}.dic")

print(f"wrote {args.out} (version {args.version}, locales: {args.locales})")
