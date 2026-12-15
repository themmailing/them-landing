// Re-cifra informes (HTML + PDFs .bin) de una contraseña a otra, mismo formato.
const fs=require('fs'),path=require('path'),crypto=require('crypto');
const [dir,oldPw,newPw]=process.argv.slice(2);
const dec=(pw,salt,iv,data,it)=>{const k=crypto.pbkdf2Sync(pw,salt,it,32,'sha256');const d=crypto.createDecipheriv('aes-256-gcm',k,iv);d.setAuthTag(data.slice(-16));return Buffer.concat([d.update(data.slice(0,-16)),d.final()])};
const enc=(pw,plain,it)=>{const salt=crypto.randomBytes(16),iv=crypto.randomBytes(12),k=crypto.pbkdf2Sync(pw,salt,it,32,'sha256');const c=crypto.createCipheriv('aes-256-gcm',k,iv);const ct=Buffer.concat([c.update(plain),c.final(),c.getAuthTag()]);return{salt,iv,ct}};
for(const f of fs.readdirSync(dir).filter(x=>x.endsWith('.html'))){
  const p=path.join(dir,f); let s=fs.readFileSync(p,'utf8');
  const m=s.match(/var P = (\{[\s\S]*?\});\n/); const P=JSON.parse(m[1]);
  const plain=dec(oldPw,Buffer.from(P.s,'base64'),Buffer.from(P.v,'base64'),Buffer.from(P.c,'base64'),P.i);
  const e=enc(newPw,plain,P.i); P.s=e.salt.toString('base64');P.v=e.iv.toString('base64');P.c=e.ct.toString('base64');
  s=s.replace(m[1],()=>JSON.stringify(P)); fs.writeFileSync(p,s);
  for(const pdf of P.pdfs){const bp=path.join(dir,pdf.file),u=fs.readFileSync(bp);
    const pl=dec(oldPw,u.slice(0,16),u.slice(16,28),u.slice(28),P.i); if(!pl.slice(0,5).toString().startsWith('%PDF'))throw new Error('no pdf '+pdf.file);
    const e2=enc(newPw,pl,P.i); fs.writeFileSync(bp,Buffer.concat([e2.salt,e2.iv,e2.ct]));}
  console.log('ok',f,P.pdfs.map(x=>x.file).join(', '));
}
