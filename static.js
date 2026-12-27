// Локальный источник данных. Сетевые запросы не нужны.
window.fetch=async function(url,opts={}){
 const key=String(url).replace(/^\.\//,'')
 if(key==='excel')return new Response(demoWorkbook(JSON.parse(opts.body)))
 if(opts.method==='POST'||!Object.hasOwn(DEMO,key))return Response.json({error:'Демо работает в режиме просмотра'},{status:403})
 return Response.json(DEMO[key])
}
function demoWorkbook(payload){
 const enc=new TextEncoder(),files=[]
 const xml=s=>String(s??'').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;')
 const ns='http://schemas.openxmlformats.org/',rel=ns+'officeDocument/2006/relationships',main=ns+'spreadsheetml/2006/main'
 const links=body=>'<Relationships xmlns="'+ns+'package/2006/relationships">'+body+'</Relationships>'
 const link=(i,t,path)=>'<Relationship Id="r'+i+'" Type="'+rel+'/'+t+'" Target="'+path+'"/>'
 const type=(path,t)=>'<Override PartName="/xl/'+path+'" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.'+t+'+xml"/>'
 let types=type('workbook.xml','sheet.main'),sheets='',rels=''
 files.push(['_rels/.rels',links(link(1,'officeDocument','xl/workbook.xml'))])
 ;(payload.sheets||[payload]).forEach((s,j)=>{
  const i=j+1,path='worksheets/sheet'+i+'.xml'
  sheets+='<sheet name="'+xml(i+' '+String(s.sheet||s.title||'Отчёт').replace(/[:\\/?*\[\]]/g,' ').slice(0,26))+'" sheetId="'+i+'" r:id="r'+i+'"/>'
  types+=type(path,'worksheet');rels+=link(i,'worksheet',path)
  const rows=[['Демонстрационная версия · ООО «Пример»'],[s.title],[s.filters],[s.details],s.headers,...s.rows]
  files.push(['xl/'+path,'<worksheet xmlns="'+main+'"><cols><col min="1" max="1" width="38" customWidth="1"/><col min="2" max="100" width="22" customWidth="1"/></cols><sheetData>'+rows.map(r=>'<row>'+r.map(v=>typeof v==='number'&&isFinite(v)?'<c><v>'+v+'</v></c>':'<c t="inlineStr"><is><t>'+xml(v)+'</t></is></c>').join('')+'</row>').join('')+'</sheetData></worksheet>'])
 })
 files.push(['xl/workbook.xml','<workbook xmlns="'+main+'" xmlns:r="'+rel+'"><sheets>'+sheets+'</sheets></workbook>'],['xl/_rels/workbook.xml.rels',links(rels)],['[Content_Types].xml','<Types xmlns="'+ns+'package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'+types+'</Types>'])
 const parts=[],directory=[]
 let offset=0,length=0
 const w=x=>[x&255,x>>8&255],d=x=>[...w(x),...w(x>>>16)]
 for(const [path,body] of files){
  const data=enc.encode(body),name=enc.encode(path)
  let crc=-1
  for(const octet of data){crc^=octet;for(let b=0;b<8;b++)crc=(crc>>>1)^((crc&1)?0xedb88320:0)}
  const fields=[...w(20),...w(0),...w(0),...w(0),...w(33),...d(~crc),...d(data.length),...d(data.length),...w(name.length),...w(0)]
  const local=Uint8Array.from([...d(0x04034b50),...fields,...name])
  const central=Uint8Array.from([...d(0x02014b50),...w(20),...fields,...Array(10).fill(0),...d(offset),...name])
  parts.push(local,data);directory.push(central);offset+=local.length+data.length;length+=central.length
 }
 return new Blob([...parts,...directory,Uint8Array.from([...d(0x06054b50),...d(0),...w(files.length),...w(files.length),...d(length),...d(offset),...w(0)])])
}

