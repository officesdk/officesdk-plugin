#!/bin/bash
# Real local model via the dark desktop MLX provider. No test plugin.
set -euo pipefail
umask 077
cd "$(dirname "$0")/../../.."
S="$PWD"
D="$HOME/.dsh-officesdk-test"
APP="$HOME/Applications/DSH 深色测试.app/Contents/Resources/DeepSeek Harness.app"
CLI="$APP/Contents/Resources/runtime/cli/bin/dsh"
STAGE="$D/local-staging/office-workspace-040"
PYTHON="${OFFICESDK_TEST_PYTHON:-python3}"
"$PYTHON" -c 'import docx,pptx,openpyxl'
test -x "$CLI" && test -f "$D/plugins/officesdk/kit/production.json" || exit 1
test "$(/usr/libexec/PlistBuddy -c 'Print CFBundleShortVersionString' "$APP/Contents/Info.plist")" = 0.4.0-rc.1
mkdir -p "$STAGE"
test "$(cd "$STAGE" && pwd -P)" = "$STAGE"
T="$(mktemp -d "$STAGE/env-XXXXXXXX")"
export T S RUN=demo W="$T/e2e"
root="$T/home/Documents/deepseek-harness/default-workspace"
mkdir -p "$root" "$T/storages" "$W/demo"
printf 'DSH fixture %s\n' "$T"
pkg="$1"
test -f "$pkg"
P="$T/profiles/web"
k="$T/plugins/officesdk"
V=0.3.0-rc.33
mkdir -p "$k/office-kit/kit" "$k/office-kit/editor" "$k/kit"
# Only clone immutable rc.33 resources and fonts on the same APFS volume.
test -d "$D/plugins/officesdk/kit/fonts"
test "$(stat -f %d "$T")" = "$(stat -f %d "$D/plugins/officesdk/kit/fonts")"
test "$(df -k "$T" | tail -1 | awk '{print $4}')" -gt 8388608
for c in kit editor; do cp -cR "$D/plugins/officesdk/office-kit/$c/$V" "$k/office-kit/$c/"; done
cp -cR "$D/plugins/officesdk/kit/fonts" "$k/kit/"
node - "$D/plugins/officesdk" "$k" "$root" "$V" <<'JS'
const fs=require('node:fs'), id=require('node:crypto').randomUUID;
const [,,source,dest,root,version]=process.argv, items={};
const kit=require(source+'/office-kit/state.json');
for (const [key,row] of Object.entries(kit.items)) if(key.split('/')[1]===version)
  items[key]={...row,dir:dest+'/office-kit/'+key};
if(Object.keys(items).length!==2)throw Error('Expected rc.33 host resources.');
fs.writeFileSync(dest+'/office-kit/state.json',JSON.stringify({items}));
const wid=id(), eid=id(), createdAt=new Date().toISOString(), dates={createdAt,updatedAt:createdAt};
fs.writeFileSync(process.env.T+'/storages/workspace.json',JSON.stringify({
  unit:{name:'workspace',version:3},global:{initialized:true,workspaceIds:[wid],archivedSessionIds:[],pinnedSessionIds:[],defaultWorkspaceId:wid},
  tables:{workspaces:{[wid]:{title:'default-workspace',defaultEnvironmentId:eid,sessionIds:[],...dates}},
    environments:{[eid]:{resources:[{kind:'dir',path:root}],...dates}}}
}));
JS
export SAMPLE=华东复盘
mkdir -p "$root/$SAMPLE"
variant=create
if [[ "${SECOND_SAMPLE:-0}" = 1 ]];then variant=create-secondary;fi
"$PYTHON" tooling/suite/workspace/fixtures.py "$root/$SAMPLE" "$variant"
(cd "$root/$SAMPLE" && shasum -a 256 Sales.xlsx Minutes.docx > "$W/demo/sources.sha256")
run=(env -i HOME="$T/home" DSH_HOME="$T" PATH=/usr/bin:/bin:/usr/sbin:/sbin:/opt/homebrew/bin LANG=zh_CN.UTF-8 "$CLI")
(cd "$root" && "${run[@]}" web --dump-config > "$T/config.yml")
target="$P/node_modules/@officesdk/officesdk-plugin-dsh"
mkdir -p "$target" "$P/node_modules/@officesdk-local"
tar -xzf "$pkg" --strip-components=1 -C "$target"
for item in qwen-mlx-dsh office-qa-dsh; do
  cp -cR "$D/profiles/desktop/node_modules/@officesdk-local/$item" "$P/node_modules/@officesdk-local/"
done
node - "$P/package.json" "$target/package.json" "$P"/node_modules/@officesdk-local/*/package.json <<'JS'
const fs=require('node:fs'),[,,file,...files]=process.argv, p=require(file);
for(const f of files){
 const m=require(f);
 p.dependencies[m.name]=m.version;
 p.dsh.profile.bundles.push(m.name);
 console.log(m.name,m.version);
}
fs.writeFileSync(file,JSON.stringify(p,null,2));
JS
cd "$root"
log="$T/boot-demo.log"
"${run[@]}" web --no-open --host 127.0.0.1 --port 0 > "$log" 2>&1 & host=$!
trap 'kill -TERM "$host" 2>/dev/null || true; wait "$host" || true' EXIT
for i in $(seq 1 80);do
  if grep -q '127.0.0.1:.*token=' "$log";then break;fi
  kill -0 "$host"
  sleep 0.35
done
node "$S/tooling/suite/workspace/dsh-real.mjs"
cd "$root/$SAMPLE"
shasum -a 256 -c "$W/demo/sources.sha256"
"$PYTHON" "$S/tooling/suite/workspace/verify-model.py" "$T"
printf 'Results %s\n' "$W/demo"
