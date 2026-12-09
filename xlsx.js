// Generador mínimo de Excel (.xlsx), sin librerías externas.
function buildWorkbook(config, records){
  const N=config.niveles.length;
  const col=i=>{let s='';for(i++;i;i=Math.floor((i-1)/26)) s=String.fromCharCode(65+(i-1)%26)+s;return s};
  const xml=s=>String(s).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g,'').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
  const cmp=(a,b)=>String(a).localeCompare(String(b),'es',{numeric:true});
  const nivel=n=>config.niveles[n-1]||'';
  const parts=g=>{const x=config.grupos.find(y=>y.nombre===g);return x?[x.curso,x.letra]:['',g]};

  // Un color por criterio: [encabezado, celdas de indicador impar, celdas de indicador par]
  const PALETTE=[['9DC3E6','DDEBF7','C9DDF1'],['A9D18E','E2F0D9','CFE5C1'],['F4B183','FBE5D6','F7D3BA'],
    ['C5A3E0','EBDFF5','DDCAEE'],['FFD966','FFF2CC','FFE9A8'],['F19CA6','FBE0E3','F7CAD0'],
    ['7FD1C8','D5F2EF','BCE9E4'],['C9B39C','EFE6DD','E3D5C6']];
  const inds=[...config.indicadores].sort((a,b)=>cmp(a.cr,b.cr)||cmp(a.id,b.id));
  const crs=[...new Set(inds.map(i=>i.cr))];
  const pal=cr=>PALETTE[Math.max(0,crs.indexOf(cr))%PALETTE.length];
  const shade=ind=>pal(ind.cr)[1+inds.filter(i=>i.cr===ind.cr).indexOf(ind)%2];
  const GREY='D9D9D9';

  // Estilos: se crean según se usan
  const fills=[], xfs=['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'], xfKeys=new Map();
  const style=({head=false,fill='',sep=false,center=head,wrap=head,dec=false}={})=>{
    const key=[head,fill,sep,center,wrap,dec].join();
    if(!xfKeys.has(key)){
      let f=0;
      if(fill){if(!fills.includes(fill)) fills.push(fill);f=2+fills.indexOf(fill)}
      xfKeys.set(key,xfs.length);
      xfs.push(`<xf numFmtId="${dec?2:0}" fontId="${head?1:0}" fillId="${f}" borderId="${sep?2:1}" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyNumberFormat="1" applyAlignment="1"><alignment ${center?'horizontal="center" ':''}vertical="center"${wrap?' wrapText="1"':''}/></xf>`);
    }
    return xfKeys.get(key);
  };

  // Ancho según el texto más largo (las letras no ocupan todas lo mismo)
  const len=t=>[...String(t)].reduce((s,c)=>s+(/[iíjlItf.,:;'()| ]/.test(c)?.6:/[mwMW]/.test(c)?1.5:/[A-ZÁÉÓÚÑ]/.test(c)?1.3:1),0);
  const fit=(...texts)=>Math.ceil(Math.max(4,...texts.flatMap(t=>String(t).split('\n')).map(len)))+2;

  // Celda: {v: valor, s: estilo}
  const cell=(v,o)=>({v,s:style(o)});
  function sheet(rows,{widths,heights={},headers=1,merges=[],freezeCols=0,onePage=true}){
    const data=rows.map((r,i)=>`<row r="${i+1}"${heights[i]?` ht="${heights[i]}" customHeight="1"`:''}>`+r.map((c,j)=>{
      const ref=col(j)+(i+1);
      if(typeof c.v==='number') return `<c r="${ref}" s="${c.s}"><v>${c.v}</v></c>`;
      if(c.v===''||c.v==null) return `<c r="${ref}" s="${i<headers?c.s:0}"/>`;
      return `<c r="${ref}" s="${c.s}" t="inlineStr"><is><t xml:space="preserve">${xml(c.v)}</t></is></c>`;
    }).join('')+'</row>').join('');
    const pane=`<pane ${freezeCols?`xSplit="${freezeCols}" `:''}ySplit="${headers}" topLeftCell="${col(freezeCols)}${headers+1}" activePane="${freezeCols?'bottomRight':'bottomLeft'}" state="frozen"/>`;
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">${onePage?'<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>':''}<sheetViews><sheetView showGridLines="0" workbookViewId="0">${pane}</sheetView></sheetViews><sheetFormatPr defaultRowHeight="15"/><cols>${widths.map((w,i)=>`<col min="${i+1}" max="${i+1}" width="${w}" customWidth="1"/>`).join('')}</cols><sheetData>${data}</sheetData>${merges.length?`<mergeCells count="${merges.length}">${merges.map(m=>`<mergeCell ref="${m}"/>`).join('')}</mergeCells>`:''}<pageMargins left="0.4" right="0.4" top="0.5" bottom="0.5" header="0.3" footer="0.3"/><pageSetup paperSize="9" orientation="landscape" fitToWidth="1" fitToHeight="0"/></worksheet>`;
  }

  // ---- Totales ----
  const people=new Map();
  const add=(g,a)=>people.set(JSON.stringify([g,a]),[g,a]);
  config.grupos.forEach(g=>g.alumnos.forEach(a=>add(g.nombre,a)));
  records.forEach(r=>add(r.grupo,r.alumno));
  const list=[...people.values()].sort((a,b)=>cmp(a[0],b[0])||cmp(a[1],b[1]));

  const head=(v,fill=GREY,sep=false)=>cell(v,{head:true,fill,sep});
  const h1=['Curso','Grupo','Alumno'].map(t=>head(t)), h2=[head(''),head(''),head('')], merges=['A1:A2','B1:B2','C1:C2'];
  const subs=[`Promedio\n(sobre ${N})`,'Nº eval.','Nivel promedio','Último nivel'];
  const wLevel=fit(...config.niveles,'Nivel promedio');
  let c0=3;
  inds.forEach(ind=>{
    const rl=ind.roles||[], w=4+rl.length*2, fill=pal(ind.cr)[0];
    h1.push(head(`CE ${ind.cr} · ${ind.id}`,fill,true));
    for(let j=1;j<w;j++) h1.push(head('',fill));
    subs.forEach((t,j)=>h2.push(head(t,fill,j===0)));
    rl.forEach(r=>h2.push(head(`${r}\n(prom. sobre ${N})`,fill),head(`Nº eval.\n${r}`,fill)));
    merges.push(`${col(c0)}1:${col(c0+w-1)}1`);
    c0+=w;
  });
  const tot=[h1,h2];
  list.forEach(([g,a])=>{
    const [curso,letra]=parts(g);
    const row=[cell(curso),cell(letra,{center:true}),cell(a)];
    inds.forEach(ind=>{
      const rs=records.filter(r=>r.grupo===g&&r.alumno===a&&r.ind===ind.id&&r.nivel).sort((x,y)=>x.clase-y.clase||x.ts-y.ts);
      const avg=rs.length?rs.reduce((s,r)=>s+r.nivel,0)/rs.length:0, fill=shade(ind);
      row.push(cell(rs.length?avg:'',{fill,sep:true,center:true,dec:true}),
        cell(rs.length||'',{fill,center:true}),
        cell(rs.length?nivel(Math.round(avg)):'',{fill,center:true}),
        cell(rs.length?nivel(rs[rs.length-1].nivel):'',{fill,center:true}));
      (ind.roles||[]).forEach(ro=>{
        const rr=rs.filter(r=>r.rol===ro);
        row.push(cell(rr.length?rr.reduce((s,r)=>s+r.nivel,0)/rr.length:'',{fill,center:true,dec:true}),cell(rr.length||'',{fill,center:true}));
      });
    });
    tot.push(row);
  });
  const totW=[fit('Curso',...list.map(p=>parts(p[0])[0])),fit('Grupo'),fit('Alumno',...list.map(p=>p[1]))]
    .concat(inds.flatMap(ind=>[fit('Promedio'),fit('Nº eval.'),wLevel,wLevel,...(ind.roles||[]).flatMap(r=>[fit(r,'(prom. sobre 3)'),fit(r,'Nº eval.')])]));

  // ---- Registros ----
  const sorted=[...records].sort((a,b)=>cmp(a.grupo,b.grupo)||a.clase-b.clase||cmp(a.alumno,b.alumno)||cmp(a.ind,b.ind)||a.ts-b.ts);
  const titles=['Curso','Grupo','Clase','Alumno','Criterio','Indicador','Rol','Valoración','Valor','Observación','Fecha'];
  const longest=Math.max(0,...records.map(r=>len(r.obs||'')));
  const wObs=Math.min(70,Math.max(30,Math.ceil(longest*1.1/3)+2));   // como mucho 3 líneas
  const regHeights={0:20};
  const regs=[titles.map(t=>head(t))].concat(sorted.map((r,i)=>{
    const ind=inds.find(x=>x.id===r.ind), cr=ind?ind.cr:'', fill=ind?shade(ind):'';
    const lines=Math.min(3,Math.max(1,Math.ceil(len(r.obs||'')*1.1/(wObs-2))));
    if(lines>1) regHeights[i+1]=lines*15;
    const [curso,letra]=parts(r.grupo), c=(v,o={})=>cell(v,{fill,...o});
    return [c(curso),c(letra,{center:true}),c(r.clase,{center:true}),c(r.alumno),c(cr?'CE '+cr:'',{center:true}),c(r.ind,{center:true}),c(r.rol||'',{center:true}),
      c(nivel(r.nivel)),c(r.nivel||'',{center:true}),c(r.obs||'',{wrap:true}),c(new Date(r.ts).toLocaleDateString('es-ES'),{center:true})];
  }));
  const regW=[fit('Curso',...sorted.map(r=>parts(r.grupo)[0])),fit('Grupo'),fit('Clase'),fit('Alumno',...list.map(p=>p[1])),
    fit('Criterio',...crs.map(c=>'CE '+c)),fit('Indicador'),fit('Rol',...inds.flatMap(i=>i.roles||[])),fit('Valoración',...config.niveles),fit('Valor'),wObs,fit('00/00/0000')];

  // ---- Leyenda ----
  const legend=[['Criterio','Indicador','Descripción','Instrumento'].map(t=>head(t))]
    .concat(inds.map(i=>{const fill=shade(i);return [cell('CE '+i.cr,{fill,center:true}),cell(i.id,{fill,center:true}),cell(i.texto,{fill}),cell(i.instr,{fill})]}),
      [[cell(''),cell(''),cell(''),cell('')]],
      [['Valor','','Nivel',''].map(t=>head(t))],
      config.niveles.map((l,i)=>[cell(i+1,{center:true}),cell(''),cell(l),cell('')]));
  const legW=[fit('Criterio'),fit('Indicador'),fit(...inds.map(i=>i.texto),...config.niveles),fit('Instrumento',...inds.map(i=>i.instr))];

  const sheets=[
    ['Totales',sheet(tot,{widths:totW,heights:{0:20,1:28},headers:2,merges,freezeCols:3,onePage:false})],
    ['Registros',sheet(regs,{widths:regW,heights:regHeights})],
    ['Leyenda',sheet(legend,{widths:legW})]
  ];
  const side=(tag,st,color)=>st?`<${tag} style="${st}"><color rgb="FF${color}"/></${tag}>`:`<${tag}/>`;
  const border=left=>`<border>${side('left',left,left==='thin'?'A6A6A6':'000000')}${side('right','thin','A6A6A6')}${side('top','thin','A6A6A6')}${side('bottom','thin','A6A6A6')}<diagonal/></border>`;
  const styles=`<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="2"><font><sz val="11"/><name val="Times New Roman"/><family val="1"/></font><font><b/><sz val="9"/><name val="Georgia"/><family val="1"/></font></fonts><fills count="${2+fills.length}"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>${fills.map(c=>`<fill><patternFill patternType="solid"><fgColor rgb="FF${c}"/><bgColor indexed="64"/></patternFill></fill>`).join('')}</fills><borders count="3"><border><left/><right/><top/><bottom/><diagonal/></border>${border('thin')}${border('medium')}</borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="${xfs.length}">${xfs.join('')}</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`;

  const R='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const decl='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
  const files=[
    ['[Content_Types].xml',decl+`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>${sheets.map((_,i)=>`<Override PartName="/xl/worksheets/sheet${i+1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('')}</Types>`],
    ['_rels/.rels',decl+`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/></Relationships>`],
    ['xl/workbook.xml',decl+`<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${R}"><sheets>${sheets.map((s,i)=>`<sheet name="${s[0]}" sheetId="${i+1}" r:id="rId${i+1}"/>`).join('')}</sheets></workbook>`],
    ['xl/_rels/workbook.xml.rels',decl+`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${sheets.map((_,i)=>`<Relationship Id="rId${i+1}" Type="${R}/worksheet" Target="worksheets/sheet${i+1}.xml"/>`).join('')}<Relationship Id="rId9" Type="${R}/styles" Target="styles.xml"/></Relationships>`],
    ['xl/styles.xml',decl+styles]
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
