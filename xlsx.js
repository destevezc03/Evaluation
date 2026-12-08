// Generador mínimo de Excel (.xlsx), sin librerías externas.
function buildWorkbook(config, records){
  const N=config.niveles.length;
  const col=i=>{let s='';for(i++;i;i=Math.floor((i-1)/26)) s=String.fromCharCode(65+(i-1)%26)+s;return s};
  const xml=s=>String(s).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g,'').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
  // estilos: 0 normal, 1 cabecera, 2 dos decimales
  function sheet(rows,{widths,headers=1,merges=[],freezeCols=0}){
    const data=rows.map((r,i)=>`<row r="${i+1}">`+r.map((v,j)=>{
      const ref=col(j)+(i+1), st=i<headers?1:(v&&v.dec!==undefined?2:0);
      if(v&&v.dec!==undefined) return `<c r="${ref}" s="${st}"><v>${v.dec}</v></c>`;
      if(typeof v==='number') return `<c r="${ref}" s="${st}"><v>${v}</v></c>`;
      return `<c r="${ref}" s="${st}" t="inlineStr"><is><t xml:space="preserve">${xml(v??'')}</t></is></c>`;
    }).join('')+'</row>').join('');
    const pane=`<pane ${freezeCols?`xSplit="${freezeCols}" `:''}ySplit="${headers}" topLeftCell="${col(freezeCols)}${headers+1}" activePane="${freezeCols?'bottomRight':'bottomLeft'}" state="frozen"/>`;
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetViews><sheetView workbookViewId="0">${pane}</sheetView></sheetViews><cols>${widths.map((w,i)=>`<col min="${i+1}" max="${i+1}" width="${w}" customWidth="1"/>`).join('')}</cols><sheetData>${data}</sheetData>${merges.length?`<mergeCells count="${merges.length}">${merges.map(m=>`<mergeCell ref="${m}"/>`).join('')}</mergeCells>`:''}</worksheet>`;
  }
  const cmp=(a,b)=>String(a).localeCompare(String(b),'es',{numeric:true});
  const nivel=n=>config.niveles[n-1]||'';
  const parts=g=>{const x=config.grupos.find(y=>y.nombre===g);return x?[x.curso,x.letra]:['',g]};

  const sorted=[...records].sort((a,b)=>cmp(a.grupo,b.grupo)||a.clase-b.clase||cmp(a.alumno,b.alumno)||cmp(a.ind,b.ind)||a.ts-b.ts);
  const regs=[['Curso','Grupo','Clase','Alumno','Indicador','Valoración','Valor','Observación','Fecha']].concat(sorted.map(r=>[
    ...parts(r.grupo),r.clase,r.alumno,r.ind,nivel(r.nivel),r.nivel||'',r.obs||'',new Date(r.ts).toLocaleDateString('es-ES')]));

  // Totales: todo el alumnado de las listas + quien tenga valoraciones
  const people=new Map();
  const add=(g,a)=>people.set(JSON.stringify([g,a]),[g,a]);
  config.grupos.forEach(g=>g.alumnos.forEach(a=>add(g.nombre,a)));
  records.forEach(r=>add(r.grupo,r.alumno));
  const inds=config.indicadores.map(i=>i.id);
  const h1=['Curso','Grupo','Alumno'], h2=['','',''], merges=['A1:A2','B1:B2','C1:C2'];
  inds.forEach((id,k)=>{
    const s=3+k*4;
    h1.push(id,'','','');h2.push(`Promedio (sobre ${N})`,'Nº evaluaciones','Nivel promedio','Último nivel');
    merges.push(`${col(s)}1:${col(s+3)}1`);
  });
  const tot=[h1,h2];
  [...people.values()].sort((a,b)=>cmp(a[0],b[0])||cmp(a[1],b[1])).forEach(([g,a])=>{
    const row=[...parts(g),a];
    inds.forEach(id=>{
      const rs=records.filter(r=>r.grupo===g&&r.alumno===a&&r.ind===id&&r.nivel).sort((x,y)=>x.clase-y.clase||x.ts-y.ts);
      if(!rs.length){row.push('',0,'','');return}
      const avg=rs.reduce((s,r)=>s+r.nivel,0)/rs.length;
      row.push({dec:avg},rs.length,nivel(Math.round(avg)),nivel(rs[rs.length-1].nivel));
    });
    tot.push(row);
  });

  const legend=[['Código','Criterio','Descripción / nivel','Instrumento']]
    .concat(config.indicadores.map(i=>[i.id,i.cr,i.texto,i.instr]),[['','','','']],
      config.niveles.map((l,i)=>[i+1,'',l,'']));

  const sheets=[
    ['Totales',sheet(tot,{widths:[10,8,28].concat(inds.flatMap(()=>[19,17,23,23])),headers:2,merges,freezeCols:3})],
    ['Registros',sheet(regs,{widths:[10,8,8,28,11,23,8,50,12]})],
    ['Leyenda',sheet(legend,{widths:[10,10,100,22]})]
  ];

  const R='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const head='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
  const files=[
    ['[Content_Types].xml',head+`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>${sheets.map((_,i)=>`<Override PartName="/xl/worksheets/sheet${i+1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('')}</Types>`],
    ['_rels/.rels',head+`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/></Relationships>`],
    ['xl/workbook.xml',head+`<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${R}"><sheets>${sheets.map((s,i)=>`<sheet name="${s[0]}" sheetId="${i+1}" r:id="rId${i+1}"/>`).join('')}</sheets></workbook>`],
    ['xl/_rels/workbook.xml.rels',head+`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${sheets.map((_,i)=>`<Relationship Id="rId${i+1}" Type="${R}/worksheet" Target="worksheets/sheet${i+1}.xml"/>`).join('')}<Relationship Id="rId9" Type="${R}/styles" Target="styles.xml"/></Relationships>`],
    ['xl/styles.xml',head+'<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFDCEBE5"/></patternFill></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="3"><xf/><xf fontId="1" fillId="2" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf><xf numFmtId="2" applyNumberFormat="1"/></cellXfs></styleSheet>']
  ].concat(sheets.map((s,i)=>[`xl/worksheets/sheet${i+1}.xml`,s[1]]));

  return new Blob([zip(files)],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
}

// ZIP sin compresión
function zip(files){
  const table=Array.from({length:256},(_,n)=>{for(let k=0;k<8;k++) n=n&1?0xEDB88320^(n>>>1):n>>>1;return n>>>0});
  const crc=b=>{let c=0xFFFFFFFF;for(const x of b) c=table[(c^x)&255]^(c>>>8);return (c^0xFFFFFFFF)>>>0};
  const enc=new TextEncoder(), parts=[], central=[];
  const le=(...f)=>{const out=[];f.forEach(([v,n])=>{for(let i=0;i<n;i++) out.push((v>>>(8*i))&255)});return new Uint8Array(out)};
  let off=0;
  for(const [name,text] of files){
    const n=enc.encode(name), d=enc.encode(text), c=crc(d);
    const common=[[20,2],[0x800,2],[0,2],[0,2],[0x21,2],[c,4],[d.length,4],[d.length,4],[n.length,2],[0,2]];
    const local=le([0x04034b50,4],...common);
    parts.push(local,n,d);
    central.push(le([0x02014b50,4],[20,2],...common,[0,2],[0,2],[0,2],[0,4],[off,4]),n);
    off+=local.length+n.length+d.length;
  }
  const size=central.reduce((s,a)=>s+a.length,0);
  const end=le([0x06054b50,4],[0,2],[0,2],[files.length,2],[files.length,2],[size,4],[off,4],[0,2]);
  const all=[...parts,...central,end];
  const out=new Uint8Array(all.reduce((s,a)=>s+a.length,0));
  let p=0;for(const a of all){out.set(a,p);p+=a.length}
  return out;
}
