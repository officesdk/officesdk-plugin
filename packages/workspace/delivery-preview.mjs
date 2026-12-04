export async function paintPreview(root,d){
const letters=n=>n>26?letters(Math.floor((n-1)/26))+String.fromCharCode(65+(n-1)%26):String.fromCharCode(64+n);
function sheet(d){
 const table=document.createElement('table'),cols=Math.max(4,...d.rows.map(r=>r.length));
 const header=table.createTHead().insertRow();for(let i=0;i<=cols;i++){const cell=document.createElement('th');cell.textContent=i?letters((d.firstColumn||1)+i-1):'';header.append(cell)}
 const body=table.createTBody(),values=new Map(d.rows.map((r,i)=>[d.rowNumbers?.[i]||i+1,r])),first=d.rowNumbers?.[0]||1;
 for(let i=first;i<first+12;i++){const row=body.insertRow(),y=document.createElement('th');y.textContent=i;row.append(y);for(let j=0;j<cols;j++)row.insertCell().textContent=values.get(i)?.[j]||''}
 root.replaceChildren(table);
}
async function paint(raw,presentation){
 const img=new Image();img.src='data:image/png;base64,'+raw;await img.decode();
 const canvas=document.createElement('canvas');canvas.width=img.width;canvas.height=img.height;
 const ctx=canvas.getContext('2d',{willReadFrequently:true});ctx.drawImage(img,0,0);
 const pixels=ctx.getImageData(0,0,img.width,img.height).data;
 let left=img.width,top=img.height,right=-1,bottom=-1;
 for(let y=0;y<img.height;y++){for(let x=0;x<img.width;x++){if(pixels[(y*img.width+x)*4+3]>=250){left=Math.min(left,x);right=Math.max(right,x);top=Math.min(top,y);bottom=Math.max(bottom,y)}}}
 if(right<left)throw Error();
 const page=document.createElement('canvas');page.width=right-left+1;page.height=bottom-top+1;page.getContext('2d').drawImage(canvas,left,top,page.width,page.height,0,0,page.width,page.height);
 if(presentation)page.className='slides';
 root.replaceChildren(page);
}
if(d.thumbnail)return paint(d.thumbnail,false);
if(d.rows)return sheet(d);
if(d.slides?.[0]?.png)return paint(d.slides[0].png,true);
if(d.title||d.slides?.[0]?.text){const title=document.createElement('strong');title.textContent=d.title||d.slides[0].text;root.append(title);for(const line of d.lines||[]){const p=document.createElement('p');p.textContent=line;root.append(p)}return}
throw Error('原件没有可用的缩略图');}
