"""Read only the version manifests of an already-open local update archive."""
import json, re, sys, zipfile
version = sys.argv[1]
try:
    with open(3, "rb", closefd=False) as stream, zipfile.ZipFile(stream) as archive:
        root = "OfficeSDK-Hermes/"
        if root+"install.command" not in archive.namelist():
            raise ValueError()
        def small(name):
            info=archive.getinfo(root+name)
            if info.file_size>16384: raise ValueError()
            return archive.read(info).decode("utf-8")
        plugin=small("package/plugin.yaml")
        runtime=json.loads(small("package/package.json"))
        ok=(re.search(r"^name:\s*officesdk\s*$",plugin,re.M) and
            re.search(r"^version:\s*"+re.escape(version)+r"\s*$",plugin,re.M) and runtime.get("version")==version)
except (OSError, ValueError, KeyError, RuntimeError, zipfile.BadZipFile):
    ok=False
sys.exit(0 if ok else 1)
