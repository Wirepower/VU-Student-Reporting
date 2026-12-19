p='src/VUSR.V4.Core/V4SetupBackupService.cs'
s=open(p).read()
old='''            var wasHub = hid.Length > 0 || hub.Any(h =>
                (e.Length > 0 && string.Equals(HubTeachers.Text(h, "E_Number"), e, StringComparison.OrdinalIgnoreCase)) ||
                (name.Length > 0 && string.Equals(HubTeachers.NameOf(h), name, StringComparison.OrdinalIgnoreCase)));
            if (!wasHub) continue;
'''
assert old in s
s=s.replace(old,'''            _ = hid;   // removal markers are kept for every removed teacher, so a backup of a restored database is identical
''')
open(p,'w').write(s)
