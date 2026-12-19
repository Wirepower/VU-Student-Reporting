#!/usr/bin/env python3
# VU Student Reporting V4 (19 Dec 2026): builds the per-user Windows installer VU-Student-Reporting-V4.msi with wixl (msitools) on Linux.
# Modelled on the Electrotechnology Hub installer (packaging/msi/build-msi.py), simplified to "Just for me" only:
# per-user install into %LOCALAPPDATA%\Programs\VU Student Reporting V4, no administrator / UAC prompt.
#   python3 packaging/msi/build-msi.py --exe out/VU-Student-Reporting-V4.exe --guide VU-Student-Reporting-V4-User-Guide.pdf --out VU-Student-Reporting-V4.msi
import argparse, os, shutil, struct, subprocess, sys, tempfile
from xml.sax.saxutils import quoteattr

HERE = os.path.dirname(os.path.abspath(__file__))
UPGRADE_CODE = "{B00FAC34-754E-42D8-8535-5335843BEBFC}"   # never change: later V4 installers upgrade this one
PRODUCT = "VU Student Reporting V4"
MANUFACTURER = "Frank Offer"
EXE = "VU-Student-Reporting-V4.exe"
VERSION = "4.0.0"

def q(msi, table):
    return subprocess.run(["msiinfo", "export", msi, table], check=True, capture_output=True, text=True).stdout

def set_summary_word_count(msi, value):
    import olefile
    with olefile.OleFileIO(msi, write_mode=True) as o:
        name = "\x05SummaryInformation"; b = bytearray(o.openstream(name).read())
        off = struct.unpack_from("<I", b, 44)[0]; n = struct.unpack_from("<I", b, off + 4)[0]
        for k in range(n):
            pid, po = struct.unpack_from("<II", b, off + 8 + 8 * k)
            if pid == 15:
                struct.pack_into("<I", b, off + po + 4, value); o.write_stream(name, bytes(b)); return
        raise SystemExit("no Word Count in the summary information")

ICON = os.path.join(HERE, "..", "..", "src", "VUSR.V4.App", "Assets", "app-icon.ico")   # 19 Dec 2026: Option A app icon

def wxs(stage, guide):
    guide_xml = ""
    if guide:
        guide_xml = f'<Component Id="UserGuide" Guid="*" Win64="yes"><File Id="GuidePdf" Source={quoteattr(guide)} KeyPath="yes"/></Component>'
    return f'''<?xml version="1.0" encoding="utf-8"?>
<Wix xmlns="http://schemas.microsoft.com/wix/2006/wi">
  <Product Id="*" Name="{PRODUCT}" Language="1033" Version="{VERSION}" Manufacturer="{MANUFACTURER}" UpgradeCode="{UPGRADE_CODE}">
    <Package InstallerVersion="500" Compressed="yes" InstallScope="perUser" Description="{PRODUCT} {VERSION}" Comments="Installs for the current user only (no administrator needed)"/>
    <MajorUpgrade AllowSameVersionUpgrades="yes" DowngradeErrorMessage="A newer version of {PRODUCT} is already installed."/>
    <Media Id="1" Cabinet="vusr.cab" EmbedCab="yes"/>
    <Property Id="ALLUSERS" Value="2"/>
    <Property Id="MSIINSTALLPERUSER" Value="1"/>
    <Property Id="ARPNOMODIFY" Value="1"/>
    <Icon Id="AppIcon.ico" SourceFile={quoteattr(os.path.abspath(ICON))}/>
    <Property Id="ARPPRODUCTICON" Value="AppIcon.ico"/>
    <Directory Id="TARGETDIR" Name="SourceDir">
      <Directory Id="LocalAppDataFolder">
        <Directory Id="ProgramsFolder" Name="Programs">
          <Directory Id="INSTALLDIR" Name="{PRODUCT}">
            <Component Id="MainExe" Guid="*" Win64="yes"><File Id="MainExeFile" Source={quoteattr(stage)} KeyPath="yes"/></Component>
            {guide_xml}
          </Directory>
        </Directory>
      </Directory>
      <Directory Id="ProgramMenuFolder"/>
      <Directory Id="DesktopFolder"/>
    </Directory>
    <DirectoryRef Id="ProgramMenuFolder">
      <Component Id="StartMenuShortcut" Guid="*" Win64="yes">
        <Shortcut Id="StartMenuV4" Name="{PRODUCT}" Description="Open {PRODUCT}" Target="[INSTALLDIR]{EXE}" WorkingDirectory="INSTALLDIR" Icon="AppIcon.ico"/>
        <RemoveFolder Id="RemoveStartMenu" On="uninstall"/>
        <RegistryValue Root="HKCU" Key="Software\\{MANUFACTURER}\\{PRODUCT}" Name="StartMenuShortcut" Type="integer" Value="1" KeyPath="yes"/>
      </Component>
    </DirectoryRef>
    <DirectoryRef Id="DesktopFolder">
      <Component Id="DesktopShortcut" Guid="*" Win64="yes">
        <Shortcut Id="DesktopV4" Name="{PRODUCT}" Description="Open {PRODUCT}" Target="[INSTALLDIR]{EXE}" WorkingDirectory="INSTALLDIR" Icon="AppIcon.ico"/>
        <RegistryValue Root="HKCU" Key="Software\\{MANUFACTURER}\\{PRODUCT}" Name="DesktopShortcut" Type="integer" Value="1" KeyPath="yes"/>
      </Component>
    </DirectoryRef>
    <Feature Id="Main" Title="{PRODUCT}" Level="1">
      <ComponentRef Id="MainExe"/>
      {"<ComponentRef Id=\"UserGuide\"/>" if guide else ""}
      <ComponentRef Id="StartMenuShortcut"/>
      <ComponentRef Id="DesktopShortcut"/>
    </Feature>
    <UIRef Id="V4UI"/>
  </Product>
</Wix>
'''

def validate(msi, guide):
    tables = subprocess.run(["msiinfo", "tables", msi], check=True, capture_output=True, text=True).stdout.split()
    for t in ["File", "Component", "Shortcut", "Upgrade", "Directory", "Media", "Feature"]:
        assert t in tables, f"no {t} table"
    props = dict(l.split("\t", 1) for l in q(msi, "Property").splitlines()[3:])
    assert props["ProductName"] == PRODUCT, props["ProductName"]
    assert props["ProductVersion"] == VERSION, props["ProductVersion"]
    assert props["UpgradeCode"] == UPGRADE_CODE, props["UpgradeCode"]
    assert props.get("ALLUSERS") == "2" and props.get("MSIINSTALLPERUSER") == "1", "not per-user"
    files = [l.split("\t")[2].split("|")[-1] for l in q(msi, "File").splitlines()[3:]]
    assert EXE in files, files
    if guide: assert os.path.basename(guide) in files, files
    sc = q(msi, "Shortcut")
    assert "StartMenuV4" in sc and "DesktopV4" in sc and f"[INSTALLDIR]{EXE}" in sc
    # 19 Dec 2026: both shortcuts and Add/Remove Programs use the custom app icon
    assert "Icon" in tables, "no Icon table"
    icons = [l.split("	")[0] for l in q(msi, "Icon").splitlines()[3:]]
    assert "AppIcon.ico" in icons, icons
    assert props.get("ARPPRODUCTICON") == "AppIcon.ico", props.get("ARPPRODUCTICON")
    rows = {l.split("\t")[0]: l.rstrip("\n").split("\t") for l in sc.splitlines()[3:]}
    for sid in ("StartMenuV4", "DesktopV4"):
        assert rows[sid][8] == "AppIcon.ico", (sid, rows[sid])
    dirs = q(msi, "Directory")
    assert "LocalAppDataFolder" in dirs and "ProgramFiles64Folder" not in dirs, dirs
    si = subprocess.run(["msiinfo", "suminfo", msi], check=True, capture_output=True, text=True).stdout
    return tables, props, files, si

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--exe", required=True)
    ap.add_argument("--guide")
    ap.add_argument("--out", required=True)
    a = ap.parse_args()
    with tempfile.TemporaryDirectory() as tmp:
        stage = os.path.join(tmp, EXE); shutil.copy(a.exe, stage)
        guide = None
        if a.guide:
            guide = os.path.join(tmp, os.path.basename(a.guide)); shutil.copy(a.guide, guide)
        w = os.path.join(tmp, "VUSR.wxs"); open(w, "w", encoding="utf-8").write(wxs(stage, guide))
        open(os.path.join(HERE, "VUSR-V4.wxs"), "w", encoding="utf-8").write(wxs(stage, guide))
        out = os.path.abspath(a.out)
        r = subprocess.run(["wixl", "-a", "x64", "--ext", "ui", "-o", out, w, os.path.join(HERE, "V4UI.wxs")], capture_output=True, text=True)
        if r.returncode:
            sys.exit("wixl failed: " + r.stderr)
        if r.stderr.strip(): print(r.stderr.strip())
        # Word Count 10 = compressed (2) + elevated privileges not required (8): installs without administrator rights
        set_summary_word_count(out, 10)
        tables, props, files, si = validate(out, guide)
        print(out, os.path.getsize(out), "bytes; files:", files)

if __name__ == "__main__":
    main()
