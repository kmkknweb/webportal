// Disposable local UI with fake services. No external endpoints.
const call=require('./server.cjs'),fs=require('node:fs')
const host='127.0.0.1:4173'
require('node:http').createServer((req,res)=>{
 res.setHeader('Content-Security-Policy',"default-src 'self'; img-src 'self' data:; style-src 'self' 'unsafe-inline'; connect-src 'self' data:; frame-ancestors 'none'")
 if(req.headers.host!==host){res.writeHead(403);return res.end()}
 if(req.url==='/api'&&req.method==='POST'&&req.headers.origin==='http://'+host){
  let body=''
  req.on('data',chunk=>{body+=chunk;if(body.length>6000000)req.destroy()})
  req.on('end',()=>{try{res.end(JSON.stringify(call(JSON.parse(body))))}catch{res.writeHead(400);res.end()}})
 }else if(req.url==='/isms.js'){
  res.setHeader('Content-Type','application/javascript; charset=utf-8')
  res.end(fs.readFileSync('isms.js','utf8').replace("const endpoint=''","const endpoint='/api'").replace("sessionStorage.getItem('portalToken')","'a'"))
 }else if(req.url==='/'){
  res.setHeader('Content-Type','text/html; charset=utf-8')
  res.end(fs.readFileSync('isms.html','utf8').replace('STAGING','ทดสอบในหน่วยความจำเท่านั้น').replace(/<link[^>]*>/g,'').replace(/<img[^>]*>/g,''))
 }else{res.writeHead(404);res.end()}
}).listen(4173,'127.0.0.1',()=>console.log('http://'+host))
