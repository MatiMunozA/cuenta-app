import { useState, useEffect, useRef } from "react";
import * as XLSX from "xlsx";

var PALETTE = ["#6366f1","#0ea5e9","#10b981","#f59e0b","#ef4444","#8b5cf6","#ec4899","#14b8a6","#f97316","#64748b"];
var VERSION = "v2.0";

var DEFAULT_AMIGOS = ["Dany","Elias","Benja","Mati"];
var DEFAULT_ITEMS = [
  { id:1, producto:"PZ Churrasco",   cantidad:1, precio:8450, divisible:false, nota:"" },
  { id:2, producto:"PZ Churrasco",   cantidad:1, precio:8450, divisible:false, nota:"" },
  { id:3, producto:"Par Chulet Sur", cantidad:1, precio:9500, divisible:false, nota:"" },
  { id:4, producto:"Pechuga Pobre",  cantidad:1, precio:8350, divisible:false, nota:"" },
  { id:5, producto:"Bebida Botella", cantidad:1, precio:2200, divisible:false, nota:"" }
];

var CLP = new Intl.NumberFormat("es-CL",{style:"currency",currency:"CLP",maximumFractionDigits:0});
function fmt(v){ return CLP.format(Math.round(Number(v)||0)); }
function getColor(amigos,nm){ var i=amigos.indexOf(nm); return PALETTE[i>=0?i%PALETTE.length:0]; }

function mkAsig(items,amigos){
  var r={};
  for(var i=0;i<items.length;i++){
    r[items[i].id]={};
    for(var j=0;j<amigos.length;j++) r[items[i].id][amigos[j]]=0;
  }
  return r;
}

async function saveState(state){
  try{ await window.storage.set("cuentaapp-v2", JSON.stringify(state)); }catch(e){}
}
async function loadState(){
  try{ var r=await window.storage.get("cuentaapp-v2"); return r?JSON.parse(r.value):null; }catch(e){return null;}
}

/* ── Modal Editar Item ── */
function EditModal(props){
  var item=props.item; var onSave=props.onSave; var onClose=props.onClose; var onDelete=props.onDelete;
  var s=useState({id:item.id,producto:item.producto,cantidad:item.cantidad,precio:item.precio,totalLinea:item.precio*item.cantidad,divisible:item.divisible||false,nota:item.nota||""});
  var d=s[0]; var setD=s[1];
  function set(f,v){ setD(function(p){ var n={id:p.id,producto:p.producto,cantidad:p.cantidad,precio:p.precio,totalLinea:p.totalLinea,divisible:p.divisible,nota:p.nota}; n[f]=v; return n; }); }
  function decC(){ setD(function(p){ var c=Math.max(0.5,parseFloat((p.cantidad-0.5).toFixed(1))); return {id:p.id,producto:p.producto,cantidad:c,precio:p.totalLinea/c,totalLinea:p.totalLinea,divisible:p.divisible,nota:p.nota}; }); }
  function incC(){ setD(function(p){ var c=parseFloat((p.cantidad+0.5).toFixed(1)); return {id:p.id,producto:p.producto,cantidad:c,precio:p.totalLinea/c,totalLinea:p.totalLinea,divisible:p.divisible,nota:p.nota}; }); }
  function onPrecio(v){ var p=v===""?0:Number(v)||0; setD(function(q){ return {id:q.id,producto:q.producto,cantidad:q.cantidad,precio:p,totalLinea:p*q.cantidad,divisible:q.divisible,nota:q.nota}; }); }
  function onTotal(v){ var t=v===""?0:Number(v)||0; var pu=d.cantidad>0?t/d.cantidad:0; setD(function(q){ return {id:q.id,producto:q.producto,cantidad:q.cantidad,precio:pu,totalLinea:t,divisible:q.divisible,nota:q.nota}; }); }
  var ov={position:"fixed",inset:0,background:"rgba(0,0,0,0.55)",zIndex:50,display:"flex",alignItems:"center",justifyContent:"center",padding:16};
  var card={background:"white",borderRadius:16,width:320,overflow:"hidden",boxShadow:"0 20px 60px rgba(0,0,0,0.3)",maxHeight:"90vh",overflowY:"auto"};
  var lbl={fontSize:11,color:"#64748b",textTransform:"uppercase",fontWeight:600,display:"block",marginBottom:4};
  var inp={width:"100%",border:"2px solid #e2e8f0",borderRadius:10,padding:"8px 12px",fontSize:14,boxSizing:"border-box",outline:"none"};
  return React.createElement("div",{style:ov},
    React.createElement("div",{style:card},
      React.createElement("div",{style:{background:"#4338ca",padding:"14px 20px",display:"flex",justifyContent:"space-between",alignItems:"center"}},
        React.createElement("p",{style:{color:"white",fontWeight:"bold",fontSize:15,margin:0}},"Editar ítem"),
        React.createElement("button",{onClick:onClose,style:{background:"rgba(255,255,255,0.2)",border:"none",color:"white",borderRadius:8,padding:"4px 10px",cursor:"pointer",fontSize:13}},"✕")
      ),
      React.createElement("div",{style:{padding:"16px 20px",display:"flex",flexDirection:"column",gap:12}},
        React.createElement("div",null,
          React.createElement("label",{style:lbl},"Producto"),
          React.createElement("input",{value:d.producto,onChange:function(e){set("producto",e.target.value)},style:inp})
        ),
        React.createElement("div",null,
          React.createElement("label",{style:lbl},"Nota (quién pidió esto)"),
          React.createElement("input",{value:d.nota,onChange:function(e){set("nota",e.target.value)},placeholder:"ej: Dany pidió sin cebolla",style:Object.assign({},inp,{fontSize:13,color:"#64748b"})})
        ),
        React.createElement("div",null,
          React.createElement("label",{style:lbl},"Cantidad (acepta decimales: 0.5, 1.5…)"),
          React.createElement("div",{style:{display:"flex",gap:8,alignItems:"center"}},
            React.createElement("button",{onClick:decC,style:{width:44,height:44,borderRadius:10,border:"2px solid #4338ca",background:"#eef2ff",fontSize:22,cursor:"pointer",fontWeight:"bold",color:"#4338ca",display:"flex",alignItems:"center",justifyContent:"center",flexShrink:0}},"-"),
            React.createElement("div",{style:{flex:1,border:"2px solid #4338ca",borderRadius:10,display:"flex",alignItems:"center",justifyContent:"center",height:44,background:"white"}},
              React.createElement("span",{style:{fontSize:20,fontWeight:"bold",color:"#1e293b"}},d.cantidad)
            ),
            React.createElement("button",{onClick:incC,style:{width:44,height:44,borderRadius:10,border:"2px solid #4338ca",background:"#eef2ff",fontSize:22,cursor:"pointer",fontWeight:"bold",color:"#4338ca",display:"flex",alignItems:"center",justifyContent:"center",flexShrink:0}},"+")
          )
        ),
        React.createElement("div",null,
          React.createElement("label",{style:lbl},"Precio unitario"),
          React.createElement("input",{type:"number",value:d.precio,min:0,onChange:function(e){onPrecio(e.target.value)},style:Object.assign({},inp,{textAlign:"right"})})
        ),
        React.createElement("div",{style:{background:"#f1f5f9",borderRadius:10,padding:"10px 12px"}},
          React.createElement("label",{style:lbl},"O ingresa el total de la línea"),
          React.createElement("input",{type:"number",value:d.totalLinea,min:0,onChange:function(e){onTotal(e.target.value)},style:Object.assign({},inp,{textAlign:"right",background:"white",border:"2px solid #cbd5e1"})}),
          React.createElement("p",{style:{fontSize:11,color:"#94a3b8",margin:"4px 0 0",textAlign:"right"}},"P.unit calc: ",React.createElement("strong",{style:{color:"#4338ca"}},fmt(d.precio)))
        ),
        React.createElement("div",{style:{background:"#f8fafc",borderRadius:10,padding:"12px 14px",display:"flex",justifyContent:"space-between",alignItems:"center"}},
          React.createElement("div",null,
            React.createElement("p",{style:{margin:0,fontWeight:600,fontSize:13,color:"#1e293b"}},"Divisible entre participantes"),
            React.createElement("p",{style:{margin:"2px 0 0",fontSize:11,color:"#94a3b8"}},d.divisible?"Se reparte entre seleccionados":"Se asigna individualmente")
          ),
          React.createElement("div",{onClick:function(){set("divisible",!d.divisible)},style:{width:44,height:24,borderRadius:12,background:d.divisible?"#4338ca":"#cbd5e1",position:"relative",cursor:"pointer"}},
            React.createElement("div",{style:{width:20,height:20,borderRadius:"50%",background:"white",position:"absolute",top:2,left:d.divisible?22:2,transition:"left 0.15s",boxShadow:"0 1px 3px rgba(0,0,0,0.2)"}})
          )
        )
      ),
      React.createElement("div",{style:{padding:"0 20px 8px"}},
        React.createElement("button",{onClick:function(){onDelete(d.id)},style:{width:"100%",padding:"10px",borderRadius:10,border:"1px solid #fca5a5",background:"#fff1f2",color:"#dc2626",fontWeight:600,cursor:"pointer",fontSize:13}},"Eliminar ítem")
      ),
      React.createElement("div",{style:{display:"flex",gap:8,padding:"0 20px 20px"}},
        React.createElement("button",{onClick:onClose,style:{flex:1,padding:"12px",borderRadius:10,border:"1px solid #e2e8f0",background:"#f8fafc",fontWeight:600,cursor:"pointer",fontSize:14}},"Cancelar"),
        React.createElement("button",{onClick:function(){onSave(d)},style:{flex:1,padding:"12px",borderRadius:10,border:"none",background:"#4338ca",color:"white",fontWeight:600,cursor:"pointer",fontSize:14}},"Guardar")
      )
    )
  );
}

/* ── Modal QR Pago ── */
function QRModal(props){
  var nm=props.nm; var monto=props.monto; var onClose=props.onClose;
  var s=useState("khipu"); var tipo=s[0]; var setTipo=s[1];

  var METODOS = {
    khipu:    { label:"Khipu",        color:"#6e2bdb", bg:"#6e2bdb", url:"https://khipu.com/cobro/nuevo?amount="+Math.round(monto)+"&currency=CLP&subject="+encodeURIComponent("Cuenta "+nm) },
    mp:       { label:"Mercado Pago", color:"#009ee3", bg:"#009ee3", url:"https://www.mercadopago.cl/checkout/v1/redirect?amount="+Math.round(monto) },
    oneclick: { label:"One Click",    color:"#e8192c", bg:"#e8192c", url:"https://webpay3g.transbank.cl/webpayserver/initTransaction?amount="+Math.round(monto)+"&buyOrder="+nm },
    mibanco:  { label:"Mi Banco",     color:"#1a56db", bg:"#1a56db", url:"https://www.mibanco.cl/transferencia?monto="+Math.round(monto)+"&glosa="+encodeURIComponent("Cuenta "+nm) }
  };

  var m=METODOS[tipo];
  var qrUrl="https://api.qrserver.com/v1/create-qr-code/?size=200x200&data="+encodeURIComponent(m.url);

  function abrirLink(){
    var a=document.createElement("a"); a.href=m.url; a.target="_blank"; a.rel="noopener";
    document.body.appendChild(a); a.click(); document.body.removeChild(a);
  }

  var ov={position:"fixed",inset:0,background:"rgba(0,0,0,0.55)",zIndex:50,display:"flex",alignItems:"center",justifyContent:"center",padding:16};

  function btnMetodo(key, label, color, activeColor){
    var active=tipo===key;
    return React.createElement("button",{
      key:key,
      onClick:function(){setTipo(key);},
      style:{padding:"7px 12px",borderRadius:10,border:"2px solid "+(active?color:"#e2e8f0"),background:active?color:"white",color:active?"white":"#64748b",fontWeight:600,cursor:"pointer",fontSize:12,transition:"all 0.15s"}
    },label);
  }

  return React.createElement("div",{style:ov},
    React.createElement("div",{style:{background:"white",borderRadius:16,width:320,overflow:"hidden",boxShadow:"0 20px 60px rgba(0,0,0,0.3)"}},
      React.createElement("div",{style:{background:"#0f172a",padding:"14px 20px",display:"flex",justifyContent:"space-between",alignItems:"center"}},
        React.createElement("div",null,
          React.createElement("p",{style:{color:"white",fontWeight:"bold",fontSize:15,margin:0}},"Pago — "+nm),
          React.createElement("p",{style:{color:"#94a3b8",fontSize:12,margin:"2px 0 0"}},"Elige medio de pago")
        ),
        React.createElement("button",{onClick:onClose,style:{background:"rgba(255,255,255,0.15)",border:"none",color:"white",borderRadius:8,padding:"4px 10px",cursor:"pointer",fontSize:13}},"✕")
      ),
      React.createElement("div",{style:{padding:"16px 20px",display:"flex",flexDirection:"column",alignItems:"center",gap:14}},
        React.createElement("p",{style:{margin:0,fontWeight:"bold",fontSize:26,color:"#1e293b"}},fmt(monto)),

        React.createElement("div",{style:{display:"grid",gridTemplateColumns:"1fr 1fr",gap:8,width:"100%"}},
          btnMetodo("khipu","Khipu","#6e2bdb"),
          btnMetodo("mp","Mercado Pago","#009ee3"),
          btnMetodo("oneclick","One Click","#e8192c"),
          btnMetodo("mibanco","Mi Banco","#1a56db")
        ),

        React.createElement("div",{style:{position:"relative"}},
          React.createElement("img",{src:qrUrl,style:{width:190,height:190,borderRadius:12,border:"3px solid "+m.color,display:"block"}}),
          React.createElement("div",{style:{position:"absolute",bottom:-8,left:"50%",transform:"translateX(-50%)",background:m.color,color:"white",fontSize:10,fontWeight:"bold",padding:"2px 10px",borderRadius:99,whiteSpace:"nowrap"}},m.label)
        ),

        React.createElement("p",{style:{fontSize:11,color:"#94a3b8",textAlign:"center",margin:0}},"Escanea el QR o toca el botón para abrir"),

        React.createElement("button",{onClick:abrirLink,style:{width:"100%",padding:"13px",borderRadius:12,border:"none",background:m.color,color:"white",fontWeight:700,cursor:"pointer",fontSize:15}},"Ir a pagar con "+m.label)
      )
    )
  );
}

/* ── Modal Participantes ── */
function ParticipantesModal(props){
  var ls=useState(props.amigos.slice()); var lista=ls[0]; var setLista=ls[1];
  var nv=useState(""); var nuevo=nv[0]; var setNuevo=nv[1];
  function agregar(){ var n=nuevo.trim(); if(n&&lista.indexOf(n)===-1){ setLista(function(p){return p.concat([n]);}); setNuevo(""); } }
  function eliminar(nm){ if(lista.length>1) setLista(function(p){return p.filter(function(a){return a!==nm;});}); }
  var ov={position:"fixed",inset:0,background:"rgba(0,0,0,0.55)",zIndex:50,display:"flex",alignItems:"center",justifyContent:"center",padding:16};
  return React.createElement("div",{style:ov},
    React.createElement("div",{style:{background:"white",borderRadius:16,width:320,overflow:"hidden",boxShadow:"0 20px 60px rgba(0,0,0,0.3)"}},
      React.createElement("div",{style:{background:"#4338ca",padding:"14px 20px"}},
        React.createElement("p",{style:{color:"white",fontWeight:"bold",fontSize:15,margin:0}},"Participantes"),
        React.createElement("p",{style:{color:"#a5b4fc",fontSize:12,margin:"2px 0 0"}},"Agrega o elimina personas")
      ),
      React.createElement("div",{style:{padding:"12px 20px",display:"flex",flexDirection:"column",gap:8,maxHeight:260,overflowY:"auto"}},
        lista.map(function(nm,i){
          return React.createElement("div",{key:nm,style:{display:"flex",alignItems:"center",gap:10,background:"#f8fafc",borderRadius:10,padding:"8px 12px"}},
            React.createElement("div",{style:{width:28,height:28,borderRadius:"50%",background:PALETTE[i%PALETTE.length],display:"flex",alignItems:"center",justifyContent:"center",color:"white",fontSize:12,fontWeight:"bold",flexShrink:0}},nm[0].toUpperCase()),
            React.createElement("span",{style:{flex:1,fontSize:14,fontWeight:500}},nm),
            React.createElement("button",{onClick:function(){eliminar(nm);},style:{width:28,height:28,borderRadius:8,border:"none",background:"transparent",fontSize:18,cursor:"pointer",color:"#94a3b8"}},"x")
          );
        })
      ),
      React.createElement("div",{style:{padding:"0 20px 8px",borderTop:"1px solid #e2e8f0"}},
        React.createElement("label",{style:{fontSize:11,color:"#64748b",textTransform:"uppercase",fontWeight:600,display:"block",margin:"12px 0 6px"}},"Agregar"),
        React.createElement("div",{style:{display:"flex",gap:8}},
          React.createElement("input",{value:nuevo,onChange:function(e){setNuevo(e.target.value);},onKeyDown:function(e){if(e.key==="Enter")agregar();},placeholder:"Nombre...",style:{flex:1,border:"2px solid #e2e8f0",borderRadius:10,padding:"8px 12px",fontSize:14,boxSizing:"border-box",outline:"none"}}),
          React.createElement("button",{onClick:agregar,style:{width:40,height:40,borderRadius:10,border:"none",background:"#4338ca",color:"white",fontSize:22,fontWeight:"bold",cursor:"pointer"}},"+")
        )
      ),
      React.createElement("div",{style:{display:"flex",gap:8,padding:"12px 20px 20px"}},
        React.createElement("button",{onClick:props.onClose,style:{flex:1,padding:"12px",borderRadius:10,border:"1px solid #e2e8f0",background:"#f8fafc",fontWeight:600,cursor:"pointer",fontSize:14}},"Cancelar"),
        React.createElement("button",{onClick:function(){props.onSave(lista);},style:{flex:1,padding:"12px",borderRadius:10,border:"none",background:"#4338ca",color:"white",fontWeight:600,cursor:"pointer",fontSize:14}},"Aplicar")
      )
    )
  );
}

/* ── App Principal ── */
export default function App(){
  var s1=useState(DEFAULT_ITEMS); var items=s1[0]; var setItems=s1[1];
  var s2=useState(DEFAULT_AMIGOS); var amigos=s2[0]; var setAmigos=s2[1];
  var s3=useState(function(){return mkAsig(DEFAULT_ITEMS,DEFAULT_AMIGOS);}); var asig=s3[0]; var setAsig=s3[1];
  var s4=useState("split"); var view=s4[0]; var setView=s4[1];
  var s5=useState(null); var editItem=s5[0]; var setEditItem=s5[1];
  var s6=useState(false); var showPartic=s6[0]; var setShowPartic=s6[1];
  var s7=useState(0); var descPct=s7[0]; var setDescPct=s7[1];
  var s8=useState(10); var propinaPct=s8[0]; var setPropinaPct=s8[1];
  var s9=useState(false); var totalesOpen=s9[0]; var setTotalesOpen=s9[1];
  var s10=useState(true); var propinaSobreDesc=s10[0]; var setPropinaSobreDesc=s10[1];
  var s11=useState(null); var imagenUrl=s11[0]; var setImagenUrl=s11[1];
  var s12=useState(null); var qrData=s12[0]; var setQrData=s12[1];
  var s13=useState(null); var editingName=s13[0]; var setEditingName=s13[1]; // {nm, val}
  var s14=useState(false); var savedOk=s14[0]; var setSavedOk=s14[1];

  // Load state on mount
  useEffect(function(){
    loadState().then(function(saved){
      if(!saved) return;
      if(saved.items) setItems(saved.items);
      if(saved.amigos) setAmigos(saved.amigos);
      if(saved.asig) setAsig(saved.asig);
      if(saved.descPct!==undefined) setDescPct(saved.descPct);
      if(saved.propinaPct!==undefined) setPropinaPct(saved.propinaPct);
      if(saved.propinaSobreDesc!==undefined) setPropinaSobreDesc(saved.propinaSobreDesc);
    });
  },[]);

  // Auto-save on state change
  useEffect(function(){
    saveState({items:items,amigos:amigos,asig:asig,descPct:descPct,propinaPct:propinaPct,propinaSobreDesc:propinaSobreDesc});
  },[items,amigos,asig,descPct,propinaPct,propinaSobreDesc]);

  function getC(nm){return getColor(amigos,nm);}

  function saveEdit(draft){
    setItems(function(p){return p.map(function(it){return it.id===draft.id?{id:draft.id,producto:draft.producto,cantidad:draft.cantidad,precio:draft.precio,divisible:draft.divisible,nota:draft.nota}:it;});});
    setAsig(function(p){
      var cur={}; for(var k in p[draft.id]) cur[k]=p[draft.id][k];
      var usado=amigos.reduce(function(s,a){return s+(cur[a]||0);},0);
      if(!draft.divisible && usado>draft.cantidad){
        var exceso=usado-draft.cantidad;
        for(var i=amigos.length-1;i>=0&&exceso>0;i--){var a=amigos[i];var q=Math.min(cur[a]||0,exceso);cur[a]=(cur[a]||0)-q;exceso-=q;}
      }
      var next={}; for(var k2 in p) next[k2]=p[k2]; next[draft.id]=cur; return next;
    });
    setEditItem(null);
  }

  function deleteItem(id){
    setItems(function(p){return p.filter(function(it){return it.id!==id;});});
    setAsig(function(p){var next={};for(var k in p){if(Number(k)!==id)next[k]=p[k];}return next;});
    setEditItem(null);
  }

  function savePartic(nuevaLista){
    setAmigos(nuevaLista);
    setAsig(function(prev){
      var next={};
      for(var i=0;i<items.length;i++){
        next[items[i].id]={};
        for(var j=0;j<nuevaLista.length;j++) next[items[i].id][nuevaLista[j]]=(prev[items[i].id]&&prev[items[i].id][nuevaLista[j]])||0;
      }
      return next;
    });
    setShowPartic(false);
  }

  function renameParticipant(oldNm,newNm){
    if(!newNm.trim()||newNm===oldNm||amigos.indexOf(newNm)!==-1){setEditingName(null);return;}
    var updated=amigos.map(function(a){return a===oldNm?newNm:a;});
    setAmigos(updated);
    setAsig(function(prev){
      var next={};
      for(var id in prev){
        next[id]={};
        for(var j=0;j<amigos.length;j++){
          var a=amigos[j];
          next[id][a===oldNm?newNm:a]=prev[id][a]||0;
        }
      }
      return next;
    });
    setEditingName(null);
  }

  function updAsig(id,nm,v){
    var it=null; for(var i=0;i<items.length;i++){if(items[i].id===id){it=items[i];break;}}
    if(!it) return;
    var val;
    if(it.divisible){
      val=v===1?1:0;
    } else {
      var otros=amigos.reduce(function(s,a){return s+(a===nm?0:(asig[id]&&asig[id][a])||0);},0);
      val=Math.max(0,Math.min(v,it.cantidad-otros));
    }
    setAsig(function(p){var ni={}; for(var k in p[id]) ni[k]=p[id][k]; ni[nm]=val; var next={}; for(var k2 in p) next[k2]=p[k2]; next[id]=ni; return next;});
  }

  function dividirTodoEntreTodos(){
    setAsig(function(prev){
      var next={};
      for(var i=0;i<items.length;i++){
        var it=items[i];
        next[it.id]={};
        if(it.divisible){
          for(var j=0;j<amigos.length;j++) next[it.id][amigos[j]]=1;
        } else {
          var porPersona=it.cantidad/amigos.length;
          for(var j2=0;j2<amigos.length;j2++) next[it.id][amigos[j2]]=parseFloat(porPersona.toFixed(2));
        }
      }
      return next;
    });
  }

  function agregarItem(){
    var maxId=items.reduce(function(m,it){return it.id>m?it.id:m;},0);
    var newId=maxId+1;
    var newItem={id:newId,producto:"Nuevo ítem",cantidad:1,precio:0,divisible:false,nota:""};
    setItems(function(p){return p.concat([newItem]);});
    setAsig(function(p){var next={}; for(var k in p) next[k]=p[k]; next[newId]={}; for(var j=0;j<amigos.length;j++) next[newId][amigos[j]]=0; return next;});
    setEditItem(newItem);
  }

  // Calculations
  var subtotalBruto=items.reduce(function(s,it){return s+Math.round(it.cantidad*it.precio);},0);
  var montoDesc=subtotalBruto*descPct/100;
  var subtotalConDesc=subtotalBruto-montoDesc;
  var basePropina=propinaSobreDesc?subtotalConDesc:subtotalBruto;
  var montoProp=basePropina*propinaPct/100;
  var totalFinal=subtotalConDesc+montoProp;
  var factor=1-descPct/100;

  function baseAmigo(nm){
    var s=0;
    for(var i=0;i<items.length;i++){
      var it=items[i]; var q=(asig[it.id]&&asig[it.id][nm])||0;
      if(it.divisible){
        if(q===1){var cnt=amigos.reduce(function(c,a){return c+((asig[it.id]&&asig[it.id][a])===1?1:0);},0); s+=cnt>0?(it.precio*it.cantidad*factor)/cnt:0;}
      } else {
        s+=q*it.precio*factor;
      }
    }
    return s;
  }
  var totalBase=amigos.reduce(function(s,nm){return s+baseAmigo(nm);},0);
  function totalAmigo(nm){ var b=baseAmigo(nm); return b+(totalBase>0?b/totalBase*montoProp:0); }

  var sinAsignar=items.filter(function(it){
    var u=amigos.reduce(function(s,a){return s+(asig[it.id]&&asig[it.id][a])||0;},0);
    return it.divisible?false:u<it.cantidad;
  });

  // WhatsApp por persona
  function waPersona(nm){
    var t=totalAmigo(nm);
    var b=baseAmigo(nm);
    var propP=totalBase>0?b/totalBase*montoProp:0;
    var lineas=["Hola "+nm+"! Acá el detalle de tu parte en la cuenta:",""];
    for(var i=0;i<items.length;i++){
      var it=items[i]; var q=(asig[it.id]&&asig[it.id][nm])||0;
      if(q>0){
        var monto;
        if(it.divisible){var cnt=amigos.reduce(function(c,a){return c+((asig[it.id]&&asig[it.id][a])===1?1:0);},0); monto=cnt>0?Math.round((it.precio*it.cantidad*factor)/cnt):0;}
        else{ monto=Math.round(q*it.precio*factor); }
        lineas.push((q>1&&!it.divisible?q+"x ":"")+it.producto+(it.nota?" ("+it.nota+")":"")+": "+fmt(monto));
      }
    }
    lineas.push(""); if(propinaPct>0) lineas.push("Propina "+propinaPct+"%: +"+fmt(propP));
    lineas.push("TOTAL: "+fmt(t));
    var url="https://wa.me/?text="+encodeURIComponent(lineas.join("\n"));
    var a=document.createElement("a"); a.href=url; a.target="_blank"; a.rel="noopener";
    document.body.appendChild(a); a.click(); document.body.removeChild(a);
  }

  // WhatsApp resumen general
  function waGeneral(){
    var lineas=["Resumen de la cuenta",""];
    for(var i=0;i<amigos.length;i++){var nm=amigos[i]; var t=totalAmigo(nm); if(t>0) lineas.push(nm+": "+fmt(t));}
    lineas.push(""); lineas.push("Total: "+fmt(totalFinal));
    var url="https://wa.me/?text="+encodeURIComponent(lineas.join("\n"));
    var a=document.createElement("a"); a.href=url; a.target="_blank"; a.rel="noopener";
    document.body.appendChild(a); a.click(); document.body.removeChild(a);
  }

  // Excel export
  function exportarExcel(){
    var rows=[];
    for(var i=0;i<items.length;i++){
      var it=items[i];
      for(var j=0;j<amigos.length;j++){
        var nm=amigos[j]; var q=(asig[it.id]&&asig[it.id][nm])||0;
        if(q>0){
          var monto;
          if(it.divisible){var cnt=amigos.reduce(function(c,a){return c+((asig[it.id]&&asig[it.id][a])===1?1:0);},0); monto=cnt>0?Math.round((it.precio*it.cantidad*factor)/cnt):0;}
          else monto=Math.round(q*it.precio*factor);
          var b2=baseAmigo(nm); var propP=totalBase>0?b2/totalBase*montoProp:0;
          rows.push({Participante:nm,Producto:it.producto,Nota:it.nota||"",Cantidad:q,Monto:monto,"Propina":Math.round(propP),"Total con propina":Math.round(monto+propP)});
        }
      }
    }
    var summary=amigos.map(function(nm){return{Participante:nm,Subtotal:Math.round(baseAmigo(nm)),"Propina":Math.round(totalBase>0?baseAmigo(nm)/totalBase*montoProp:0),Total:Math.round(totalAmigo(nm))};});
    var wb=XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(summary),"Resumen");
    XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(rows),"Detalle");
    XLSX.writeFile(wb,"cuenta_"+new Date().toISOString().slice(0,10)+".xlsx");
  }

  // Imagen resumen
  function generarImagen(){
    var canvas=document.createElement("canvas"); var W=640; var pad=32;
    var H=100+amigos.length*120+items.length*22+140;
    canvas.width=W; canvas.height=H;
    var ctx=canvas.getContext("2d");
    ctx.fillStyle="#f8fafc"; ctx.fillRect(0,0,W,H);
    ctx.fillStyle="#0f172a"; ctx.fillRect(0,0,W,72);
    ctx.fillStyle="white"; ctx.font="bold 20px sans-serif"; ctx.fillText("Don Nicola Rotiseria",pad,30);
    ctx.fillStyle="#94a3b8"; ctx.font="13px sans-serif";
    ctx.fillText("Dsc "+descPct+"% | Prop "+propinaPct+"% | Total: "+fmt(totalFinal),pad,52);
    ctx.fillStyle="#6366f1"; ctx.fillRect(0,72,W,4);
    var y=90;
    for(var pi=0;pi<amigos.length;pi++){
      var pnm=amigos[pi]; var col=getC(pnm); var pt=totalAmigo(pnm);
      ctx.fillStyle=col; ctx.fillRect(pad,y,W-pad*2,34);
      ctx.fillStyle="rgba(255,255,255,0.25)"; ctx.beginPath(); ctx.arc(pad+17,y+17,12,0,Math.PI*2); ctx.fill();
      ctx.fillStyle="white"; ctx.font="bold 12px sans-serif"; ctx.textAlign="center"; ctx.fillText(pnm[0].toUpperCase(),pad+17,y+22);
      ctx.textAlign="left"; ctx.font="bold 14px sans-serif"; ctx.fillText(pnm,pad+36,y+22);
      ctx.textAlign="right"; ctx.font="bold 15px sans-serif"; ctx.fillText(fmt(pt),W-pad,y+22);
      ctx.textAlign="left"; y+=42;
      for(var pj=0;pj<items.length;pj++){
        var pit=items[pj]; var pq=(asig[pit.id]&&asig[pit.id][pnm])||0;
        if(pq>0){
          var pm; if(pit.divisible){var pc=amigos.reduce(function(c,a){return c+((asig[pit.id]&&asig[pit.id][a])===1?1:0);},0); pm=pc>0?Math.round((pit.precio*pit.cantidad*factor)/pc):0;} else pm=Math.round(pq*pit.precio*factor);
          ctx.fillStyle=col+"22"; ctx.fillRect(pad,y,W-pad*2,20);
          ctx.fillStyle="#475569"; ctx.font="12px sans-serif"; ctx.fillText((pq>1&&!pit.divisible?pq+"x ":"")+pit.producto+(pit.nota?" ("+pit.nota+")":""),pad+8,y+14);
          ctx.textAlign="right"; ctx.fillStyle="#1e293b"; ctx.font="bold 12px sans-serif"; ctx.fillText(fmt(pm),W-pad-8,y+14);
          ctx.textAlign="left"; y+=22;
        }
      }
      y+=12;
    }
    y+=8; ctx.fillStyle="#1e293b"; ctx.fillRect(pad,y,W-pad*2,68);
    ctx.fillStyle="#94a3b8"; ctx.font="12px sans-serif"; ctx.fillText("Subtotal: "+fmt(subtotalBruto),pad+12,y+18);
    if(descPct>0){ctx.fillStyle="#6ee7b7"; ctx.fillText("Dsc "+descPct+"%: -"+fmt(montoDesc),pad+12,y+36);}
    if(propinaPct>0){ctx.fillStyle="#fcd34d"; ctx.fillText("Propina "+propinaPct+"%: +"+fmt(montoProp),pad+12,y+54);}
    ctx.fillStyle="white"; ctx.font="bold 17px sans-serif"; ctx.textAlign="right"; ctx.fillText("TOTAL: "+fmt(totalFinal),W-pad-12,y+54);
    ctx.textAlign="left";
    setImagenUrl(canvas.toDataURL("image/png"));
  }

  // Guardar manualmente
  function guardarManual(){
    saveState({items:items,amigos:amigos,asig:asig,descPct:descPct,propinaPct:propinaPct,propinaSobreDesc:propinaSobreDesc}).then(function(){setSavedOk(true); setTimeout(function(){setSavedOk(false);},2000);});
  }

  var rowS={display:"flex",justifyContent:"space-between",alignItems:"center",padding:"8px 0",borderBottom:"1px solid #e2e8f0"};
  var btnHdr={background:"rgba(255,255,255,0.18)",color:"white",border:"none",padding:"6px 10px",borderRadius:8,fontSize:12,fontWeight:600,cursor:"pointer"};

  /* ── TABLA ── */
  function renderTabla(){
    var minW=(580+amigos.length*90)+"px";
    return React.createElement("div",{style:{overflowX:"auto",paddingBottom:280}},
      React.createElement("table",{style:{borderCollapse:"collapse",fontSize:13,minWidth:minW}},
        React.createElement("thead",null,
          React.createElement("tr",null,
            React.createElement("th",{colSpan:5,style:{background:"#1e293b",color:"white",textAlign:"left",padding:"8px 12px",fontSize:11,textTransform:"uppercase",letterSpacing:"0.05em",borderRight:"2px solid #475569"}},
              "Boleta · ",React.createElement("span",{style:{color:"#94a3b8",textTransform:"none",fontWeight:"normal",fontSize:10}},"toca ✏️ para editar · ",React.createElement("span",{style:{color:"#fbbf24",cursor:"pointer"},onClick:dividirTodoEntreTodos},"⚡ Dividir todo entre todos"))
            ),
            amigos.map(function(nm){
              var col=getC(nm);
              if(editingName&&editingName.nm===nm){
                return React.createElement("th",{key:nm,rowSpan:2,style:{background:col,padding:"4px",minWidth:88,verticalAlign:"middle"}},
                  React.createElement("input",{
                    autoFocus:true,
                    value:editingName.val,
                    onChange:function(e){setEditingName({nm:nm,val:e.target.value});},
                    onBlur:function(){renameParticipant(nm,editingName.val);},
                    onKeyDown:function(e){if(e.key==="Enter")renameParticipant(nm,editingName.val); if(e.key==="Escape")setEditingName(null);},
                    style:{width:"80px",textAlign:"center",border:"none",borderRadius:6,padding:"4px",fontSize:12,fontWeight:"bold",outline:"2px solid white"}
                  })
                );
              }
              return React.createElement("th",{key:nm,rowSpan:2,
                onClick:function(){setEditingName({nm:nm,val:nm});},
                style:{background:col,color:"white",padding:"8px 4px",textAlign:"center",fontSize:13,fontWeight:"bold",borderRight:"1px solid #e2e8f0",minWidth:88,verticalAlign:"middle",cursor:"pointer"},
                title:"Toca para editar nombre"},
                nm,React.createElement("span",{style:{fontSize:9,opacity:0.7,display:"block",marginTop:2}},"✏️ editar")
              );
            }),
            React.createElement("th",{rowSpan:2,style:{background:"#1e293b",color:"white",textAlign:"center",padding:"8px",fontSize:11,textTransform:"uppercase",minWidth:60,verticalAlign:"middle"}},"Resta")
          ),
          React.createElement("tr",null,
            React.createElement("th",{style:{background:"#f1f5f9",color:"#64748b",padding:"6px 8px",textAlign:"center",fontWeight:600,fontSize:12,width:36}},""),
            React.createElement("th",{style:{background:"#f1f5f9",color:"#64748b",padding:"6px 8px",textAlign:"left",fontWeight:600,fontSize:12,minWidth:160}},"Producto"),
            React.createElement("th",{style:{background:"#f1f5f9",color:"#64748b",padding:"6px 8px",textAlign:"center",fontWeight:600,fontSize:12,width:56}},"Cant."),
            React.createElement("th",{style:{background:"#f1f5f9",color:"#64748b",padding:"6px 8px",textAlign:"right",fontWeight:600,fontSize:12,width:90}},"P.Unit"),
            React.createElement("th",{style:{background:"#f1f5f9",color:"#64748b",padding:"6px 8px",textAlign:"right",fontWeight:600,fontSize:12,width:90,borderRight:"2px solid #cbd5e1"}},"Total"),

          )
        ),
        React.createElement("tbody",null,
          items.map(function(it,idx){
            var usados=amigos.reduce(function(s,a){return s+(asig[it.id]&&asig[it.id][a])||0;},0);
            var resta=it.divisible?0:it.cantidad-usados;
            var bg=idx%2===0?"white":"#f8fafc";
            var pencil=React.createElement("svg",{width:14,height:14,viewBox:"0 0 24 24",fill:"none",stroke:"#4338ca",strokeWidth:"2.5",strokeLinecap:"round",strokeLinejoin:"round"},
              React.createElement("path",{d:"M11 4H4a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2v-7"}),
              React.createElement("path",{d:"M18.5 2.5a2.121 2.121 0 0 1 3 3L12 15l-4 1 1-4 9.5-9.5z"})
            );
            var divIcon=it.divisible?React.createElement("span",{style:{marginLeft:5,color:"#4338ca",fontSize:10}},"÷"):null;
            return React.createElement("tr",{key:it.id,style:{background:bg,borderBottom:"1px solid #e2e8f0"}},
              React.createElement("td",{style:{padding:"6px 8px",textAlign:"center",background:bg}},
                React.createElement("button",{onClick:function(){setEditItem(it);},style:{width:28,height:28,borderRadius:8,background:"#eef2ff",border:"none",cursor:"pointer",display:"flex",alignItems:"center",justifyContent:"center"}},pencil)
              ),
              React.createElement("td",{style:{padding:"6px 8px",color:"#1e293b",fontSize:13}},
                it.producto,divIcon,
                it.nota?React.createElement("div",{style:{fontSize:10,color:"#94a3b8",marginTop:1}},it.nota):null
              ),
              React.createElement("td",{style:{padding:"6px 8px",textAlign:"center",fontWeight:600,color:"#475569"}},(it.cantidad%1===0)?it.cantidad:it.cantidad.toFixed(1)),
              React.createElement("td",{style:{padding:"6px 8px",textAlign:"right",color:"#64748b",whiteSpace:"nowrap"}},fmt(it.precio)),
              React.createElement("td",{style:{padding:"6px 8px",textAlign:"right",fontWeight:600,color:"#1e293b",whiteSpace:"nowrap",borderRight:"2px solid #cbd5e1"}},fmt(Math.round(it.precio*it.cantidad))),
              amigos.map(function(nm){
                var q=(asig[it.id]&&asig[it.id][nm])||0; var col=getC(nm);
                if(it.divisible){
                  var on=q===1;
                  var cnt=amigos.reduce(function(c,a){return c+((asig[it.id]&&asig[it.id][a])===1?1:0);},0);
                  var share=on&&cnt>0?Math.round((it.precio*it.cantidad)/cnt):0;
                  return React.createElement("td",{key:nm,style:{padding:"3px 4px",textAlign:"center",background:on?col+"18":"",borderRight:"1px solid #e2e8f0"}},
                    React.createElement("div",{style:{display:"flex",flexDirection:"column",alignItems:"center",gap:2}},
                      React.createElement("button",{onClick:function(){updAsig(it.id,nm,on?0:1);},style:{width:32,height:22,borderRadius:6,border:"1px solid "+(on?col:"#e2e8f0"),background:on?col:"white",color:on?"white":"#94a3b8",fontSize:12,fontWeight:"bold",cursor:"pointer",lineHeight:1,padding:0}},on?"✓":"—"),
                      on?React.createElement("span",{style:{fontSize:10,color:col,fontWeight:"bold",whiteSpace:"nowrap"}},fmt(share)):null
                    )
                  );
                }
                var otros=amigos.reduce(function(s,a){return s+(a===nm?0:(asig[it.id]&&asig[it.id][a])||0);},0);
                var maxQ=it.cantidad-otros;
                return React.createElement("td",{key:nm,style:{padding:"3px 4px",textAlign:"center",background:q>0?col+"18":"",borderRight:"1px solid #e2e8f0"}},
                  React.createElement("div",{style:{display:"flex",alignItems:"center",justifyContent:"center",gap:3}},
                    React.createElement("button",{onClick:function(){updAsig(it.id,nm,parseFloat((q-0.5).toFixed(1)));},disabled:q<=0,style:{width:24,height:24,borderRadius:6,border:"1px solid "+(q>0?col:"#e2e8f0"),background:q>0?col+"22":"#f8fafc",color:q>0?col:"#cbd5e1",fontSize:16,fontWeight:"bold",cursor:q>0?"pointer":"default",lineHeight:1,padding:0,display:"flex",alignItems:"center",justifyContent:"center"}},"-"),
                    React.createElement("span",{style:{width:22,textAlign:"center",fontWeight:"bold",fontSize:13,color:q>0?col:"#94a3b8"}},q%1===0?q:q.toFixed(1)),
                    React.createElement("button",{onClick:function(){updAsig(it.id,nm,parseFloat((q+0.5).toFixed(1)));},disabled:q>=maxQ,style:{width:24,height:24,borderRadius:6,border:"1px solid "+(q<maxQ?col:"#e2e8f0"),background:q<maxQ?col+"22":"#f8fafc",color:q<maxQ?col:"#cbd5e1",fontSize:16,fontWeight:"bold",cursor:q<maxQ?"pointer":"default",lineHeight:1,padding:0,display:"flex",alignItems:"center",justifyContent:"center"}},"+")
                  )
                );
              }),
              React.createElement("td",{style:{padding:"6px 8px",textAlign:"center",fontWeight:"bold",color:it.divisible?"#10b981":resta>0?"#f97316":"#10b981"}},
                it.divisible?"÷":resta>0?resta:"OK"
              )
            );
          })
        ),
        React.createElement("tfoot",null,
          React.createElement("tr",{style:{borderTop:"2px solid #475569",background:"#1e293b"}},
            React.createElement("td",{colSpan:2,style:{padding:"10px 12px",fontWeight:"bold",color:"white",fontSize:14}},"SUBTOTAL"),
            React.createElement("td",null),React.createElement("td",null),
            React.createElement("td",{style:{padding:"10px 8px",textAlign:"right",fontWeight:"bold",color:"white",whiteSpace:"nowrap",borderRight:"2px solid #475569"}},fmt(subtotalBruto)),
            amigos.map(function(nm){
              var raw=0;
              for(var ii=0;ii<items.length;ii++){var tit=items[ii];var tq=(asig[tit.id]&&asig[tit.id][nm])||0;
                if(tit.divisible){if(tq===1){var tc=amigos.reduce(function(c,a){return c+((asig[tit.id]&&asig[tit.id][a])===1?1:0);},0);raw+=tc>0?Math.round((tit.precio*tit.cantidad)/tc):0;}}
                else raw+=tq*tit.precio;
              }
              return React.createElement("td",{key:nm,style:{padding:"10px 4px",textAlign:"center",borderRight:"1px solid #475569"}},
                React.createElement("span",{style:{fontWeight:"bold",fontSize:13,color:getC(nm),whiteSpace:"nowrap"}},raw>0?fmt(raw):"--")
              );
            }),
            React.createElement("td",{style:{padding:"10px 8px",textAlign:"center",color:"#fb923c",fontWeight:"bold"}},"--")
          )
        )
      ),
      React.createElement("div",{style:{padding:"8px 16px 12px",background:"white",borderTop:"1px dashed #e2e8f0",display:"flex",gap:8,alignItems:"center"}},
        React.createElement("button",{onClick:agregarItem,style:{display:"flex",alignItems:"center",gap:6,background:"#eef2ff",border:"2px dashed #818cf8",borderRadius:10,padding:"8px 16px",cursor:"pointer",color:"#4338ca",fontWeight:600,fontSize:13}},
          React.createElement("span",{style:{fontSize:18,lineHeight:1}},"+")," Agregar ítem"
        ),
        React.createElement("button",{onClick:dividirTodoEntreTodos,style:{display:"flex",alignItems:"center",gap:6,background:"#fefce8",border:"2px dashed #fbbf24",borderRadius:10,padding:"8px 16px",cursor:"pointer",color:"#d97706",fontWeight:600,fontSize:13}},
          "⚡ Dividir todo entre todos"
        )
      )
    );
  }

  /* ── RESUMEN ── */
  function renderResumen(){
    return React.createElement("div",{style:{padding:"16px",maxWidth:560,margin:"0 auto",width:"100%",display:"flex",flexDirection:"column",gap:12,paddingBottom:200,boxSizing:"border-box"}},
      React.createElement("div",{style:{display:"flex",gap:8,flexWrap:"wrap"}},
        React.createElement("button",{onClick:function(){setShowPartic(true);},style:{flex:1,padding:"12px 14px",border:"2px dashed #818cf8",borderRadius:16,background:"transparent",color:"#4f46e5",fontWeight:600,fontSize:13,cursor:"pointer",whiteSpace:"nowrap"}},"+ Participantes"),
        React.createElement("button",{onClick:waGeneral,style:{padding:"12px 14px",border:"none",borderRadius:16,background:"#25D366",color:"white",fontWeight:700,fontSize:13,cursor:"pointer",whiteSpace:"nowrap"}},"📨 WA General"),
        React.createElement("button",{onClick:exportarExcel,style:{padding:"12px 14px",border:"none",borderRadius:16,background:"#10b981",color:"white",fontWeight:700,fontSize:13,cursor:"pointer",whiteSpace:"nowrap"}},"📊 Excel"),
        React.createElement("button",{onClick:generarImagen,style:{padding:"12px 14px",border:"none",borderRadius:16,background:"#0f172a",color:"white",fontWeight:700,fontSize:13,cursor:"pointer",whiteSpace:"nowrap"}},"🖼 Imagen")
      ),
      amigos.map(function(nm){
        var t=totalAmigo(nm); var b=baseAmigo(nm); var col=getC(nm);
        var propP=totalBase>0?b/totalBase*montoProp:0;
        var myItems=items.filter(function(it){return (asig[it.id]&&asig[it.id][nm])||0>0;});
        return React.createElement("div",{key:nm,style:{background:"white",borderRadius:16,overflow:"hidden",boxShadow:"0 1px 4px rgba(0,0,0,0.08)",border:"1px solid #e2e8f0"}},
          React.createElement("div",{style:{background:col,padding:"12px 16px",display:"flex",justifyContent:"space-between",alignItems:"center"}},
            React.createElement("div",{style:{display:"flex",alignItems:"center",gap:8}},
              React.createElement("div",{style:{width:32,height:32,borderRadius:"50%",background:"rgba(255,255,255,0.25)",display:"flex",alignItems:"center",justifyContent:"center",color:"white",fontWeight:"bold",fontSize:14}},nm[0].toUpperCase()),
              React.createElement("span",{style:{color:"white",fontWeight:"bold",fontSize:15}},nm)
            ),
            React.createElement("div",{style:{display:"flex",alignItems:"center",gap:8}},
              React.createElement("span",{style:{color:"white",fontWeight:"bold",fontSize:20}},fmt(t)),
              React.createElement("button",{onClick:function(){waPersona(nm);},style:{background:"rgba(255,255,255,0.2)",border:"none",color:"white",borderRadius:8,padding:"4px 8px",fontSize:12,cursor:"pointer",fontWeight:600}},"WA"),
              React.createElement("button",{onClick:function(){setQrData({nm:nm,monto:t});},style:{background:"rgba(255,255,255,0.2)",border:"none",color:"white",borderRadius:8,padding:"4px 8px",fontSize:12,cursor:"pointer",fontWeight:600}},"QR")
            )
          ),
          React.createElement("div",{style:{padding:"8px 16px"}},
            myItems.length===0
              ?React.createElement("p",{style:{color:"#94a3b8",fontSize:13,padding:"8px 0",fontStyle:"italic",margin:0}},"Sin ítems asignados")
              :React.createElement("div",null,
                myItems.map(function(it){
                  var q=(asig[it.id]&&asig[it.id][nm])||0; var monto;
                  if(it.divisible){var cnt=amigos.reduce(function(c,a){return c+((asig[it.id]&&asig[it.id][a])===1?1:0);},0); monto=cnt>0?Math.round((it.precio*it.cantidad*factor)/cnt):0;}
                  else monto=Math.round(q*it.precio*factor);
                  return React.createElement("div",{key:it.id,style:{display:"flex",justifyContent:"space-between",padding:"5px 0",borderBottom:"1px solid #f8fafc",fontSize:13}},
                    React.createElement("div",null,
                      React.createElement("span",{style:{color:"#64748b"}},(q>1&&!it.divisible?(q%1===0?q:q.toFixed(1))+"x ":"")+it.producto),
                      it.nota?React.createElement("span",{style:{color:"#94a3b8",fontSize:11,marginLeft:4}},"("+it.nota+")"):null
                    ),
                    React.createElement("span",{style:{color:"#1e293b",fontWeight:600,whiteSpace:"nowrap"}},fmt(monto))
                  );
                }),
                montoProp>0?React.createElement("div",{style:{display:"flex",justifyContent:"space-between",padding:"5px 0",borderBottom:"1px solid #f8fafc",fontSize:13}},
                  React.createElement("span",{style:{color:"#d97706"}},"Propina "+propinaPct+"%"),
                  React.createElement("span",{style:{color:"#d97706",fontWeight:600}},"+"+fmt(propP))
                ):null,
                React.createElement("div",{style:{display:"flex",justifyContent:"space-between",padding:"6px 0 2px",fontSize:14}},
                  React.createElement("span",{style:{color:"#1e293b",fontWeight:"bold"}},"Total"),
                  React.createElement("span",{style:{color:"#1e293b",fontWeight:"bold",whiteSpace:"nowrap"}},fmt(t))
                )
              )
          )
        );
      })
    );
  }

  /* ── TOTALES PANEL ── */
  function renderTotales(){
    return React.createElement("div",{style:{position:"fixed",bottom:0,left:0,right:0,zIndex:20,background:"white",borderTop:"2px solid #e2e8f0",boxShadow:"0 -4px 20px rgba(0,0,0,0.08)"}},
      React.createElement("button",{onClick:function(){setTotalesOpen(function(o){return !o;});},style:{width:"100%",display:"flex",justifyContent:"space-between",alignItems:"center",padding:"12px 16px",background:"transparent",border:"none",cursor:"pointer",textAlign:"left",boxSizing:"border-box"}},
        React.createElement("div",{style:{display:"flex",alignItems:"center",gap:10,flexWrap:"wrap"}},
          React.createElement("span",{style:{fontWeight:"bold",color:"#1e293b",fontSize:14}},"Totales"),
          React.createElement("span",{style:{color:"#64748b",fontSize:12}},"Bruto: "+fmt(subtotalBruto)),
          descPct>0?React.createElement("span",{style:{color:"#059669",fontSize:12}},"Dsc "+descPct+"%: -"+fmt(montoDesc)):null,
          React.createElement("span",{style:{color:"#d97706",fontSize:12}},"Prop "+propinaPct+"%: +"+fmt(montoProp))
        ),
        React.createElement("div",{style:{display:"flex",alignItems:"center",gap:8,flexShrink:0}},
          React.createElement("span",{style:{fontWeight:"bold",color:"#4338ca",fontSize:16}},fmt(totalFinal)),
          React.createElement("span",{style:{color:"#94a3b8",fontSize:16}},totalesOpen?"v":"^")
        )
      ),
      totalesOpen?React.createElement("div",{style:{borderTop:"1px solid #e2e8f0",padding:"14px 16px",background:"#f8fafc"}},
        React.createElement("div",{style:{maxWidth:480,margin:"0 auto"}},
          React.createElement("div",{style:rowS},React.createElement("span",{style:{color:"#64748b",fontSize:13}},"Subtotal bruto"),React.createElement("span",{style:{fontWeight:600,color:"#1e293b",fontSize:13}},fmt(subtotalBruto))),
          React.createElement("div",{style:Object.assign({},rowS,{gap:12})},
            React.createElement("div",{style:{display:"flex",alignItems:"center",gap:8,flex:1}},
              React.createElement("span",{style:{color:"#059669",fontSize:13}},"Descuento"),
              React.createElement("div",{style:{display:"flex",alignItems:"center",border:"1px solid #6ee7b7",borderRadius:8,overflow:"hidden",background:"white"}},
                React.createElement("input",{type:"number",min:0,max:100,value:descPct,onChange:function(e){setDescPct(Math.min(100,Math.max(0,Number(e.target.value)||0)));},style:{width:44,textAlign:"center",border:"none",padding:"4px",fontSize:13,fontWeight:"bold",color:"#059669",outline:"none"}}),
                React.createElement("span",{style:{padding:"0 6px",fontSize:12,color:"#059669",background:"#f0fdf4",fontWeight:600}},"%")
              )
            ),
            React.createElement("span",{style:{fontWeight:"bold",color:"#059669",fontSize:14,whiteSpace:"nowrap"}},"- "+fmt(montoDesc))
          ),
          React.createElement("div",{style:rowS},React.createElement("span",{style:{color:"#64748b",fontSize:13}},"Subtotal c/descuento"),React.createElement("span",{style:{fontWeight:600,color:"#1e293b",fontSize:13}},fmt(subtotalConDesc))),
          React.createElement("div",{style:Object.assign({},rowS,{gap:12})},
            React.createElement("div",{style:{display:"flex",alignItems:"center",gap:8,flex:1}},
              React.createElement("span",{style:{color:"#d97706",fontSize:13}},"Propina"),
              React.createElement("div",{style:{display:"flex",alignItems:"center",border:"1px solid #fcd34d",borderRadius:8,overflow:"hidden",background:"white"}},
                React.createElement("input",{type:"number",min:0,max:100,value:propinaPct,onChange:function(e){setPropinaPct(Math.min(100,Math.max(0,Number(e.target.value)||0)));},style:{width:44,textAlign:"center",border:"none",padding:"4px",fontSize:13,fontWeight:"bold",color:"#d97706",outline:"none"}}),
                React.createElement("span",{style:{padding:"0 6px",fontSize:12,color:"#d97706",background:"#fffbeb",fontWeight:600}},"%")
              )
            ),
            React.createElement("span",{style:{fontWeight:"bold",color:"#d97706",fontSize:14,whiteSpace:"nowrap"}},"+ "+fmt(montoProp))
          ),
          React.createElement("div",{style:Object.assign({},rowS,{flexWrap:"wrap",gap:8})},
            React.createElement("span",{style:{fontSize:12,color:"#64748b"}},"Propina sobre:"),
            React.createElement("div",{style:{display:"flex",background:"#f1f5f9",borderRadius:8,padding:2,gap:2}},
              React.createElement("button",{onClick:function(){setPropinaSobreDesc(false);},style:{padding:"4px 10px",borderRadius:6,border:"none",fontSize:12,fontWeight:600,cursor:"pointer",background:!propinaSobreDesc?"#d97706":"transparent",color:!propinaSobreDesc?"white":"#64748b"}},"Bruto"),
              React.createElement("button",{onClick:function(){setPropinaSobreDesc(true);},style:{padding:"4px 10px",borderRadius:6,border:"none",fontSize:12,fontWeight:600,cursor:"pointer",background:propinaSobreDesc?"#d97706":"transparent",color:propinaSobreDesc?"white":"#64748b"}},"Post dsc")
            )
          ),
          React.createElement("div",{style:{display:"flex",justifyContent:"space-between",alignItems:"center",padding:"12px 0 0"}},
            React.createElement("span",{style:{fontWeight:"bold",color:"#1e293b",fontSize:16}},"TOTAL FINAL"),
            React.createElement("span",{style:{fontWeight:"bold",color:"#4338ca",fontSize:24}},fmt(totalFinal))
          ),
          React.createElement("div",{style:{marginTop:10,paddingTop:10,borderTop:"1px solid #e2e8f0"}},
            React.createElement("div",{style:{display:"flex",flexWrap:"wrap",gap:8}},
              amigos.map(function(nm){var col=getC(nm);
                return React.createElement("div",{key:nm,style:{display:"flex",alignItems:"center",gap:6,background:"white",border:"1px solid "+col+"66",borderRadius:12,padding:"5px 10px"}},
                  React.createElement("div",{style:{width:16,height:16,borderRadius:"50%",background:col,display:"flex",alignItems:"center",justifyContent:"center",color:"white",fontSize:9,fontWeight:"bold"}},nm[0]),
                  React.createElement("span",{style:{fontSize:12,color:"#475569"}},nm),
                  React.createElement("span",{style:{fontWeight:"bold",fontSize:13,color:col}},fmt(totalAmigo(nm)))
                );
              })
            )
          )
        )
      ):null
    );
  }

  var hdrStyle={background:"#4338ca",color:"white",padding:"12px 16px",display:"flex",justifyContent:"space-between",alignItems:"center",position:"sticky",top:0,zIndex:30,boxShadow:"0 2px 8px rgba(0,0,0,0.2)"};

  return React.createElement("div",{style:{minHeight:"100vh",background:"#f8fafc",display:"flex",flexDirection:"column"}},
    imagenUrl?React.createElement("div",{style:{position:"fixed",inset:0,background:"rgba(0,0,0,0.85)",zIndex:60,display:"flex",flexDirection:"column",alignItems:"center",justifyContent:"center",padding:16}},
      React.createElement("div",{style:{background:"white",borderRadius:16,overflow:"hidden",maxWidth:560,width:"100%"}},
        React.createElement("div",{style:{background:"#0f172a",padding:"12px 16px",display:"flex",justifyContent:"space-between",alignItems:"center"}},
          React.createElement("div",null,
            React.createElement("p",{style:{color:"white",fontWeight:"bold",fontSize:14,margin:0}},"Mantén presionada la imagen para guardar"),
            React.createElement("p",{style:{color:"#94a3b8",fontSize:12,margin:"2px 0 0"}},"Luego elige 'Guardar en Fotos'")
          ),
          React.createElement("button",{onClick:function(){setImagenUrl(null);},style:{background:"rgba(255,255,255,0.15)",border:"none",color:"white",borderRadius:8,padding:"6px 12px",fontSize:13,fontWeight:600,cursor:"pointer"}},"Cerrar")
        ),
        React.createElement("img",{src:imagenUrl,style:{width:"100%",display:"block"}})
      )
    ):null,
    qrData?React.createElement(QRModal,{nm:qrData.nm,monto:qrData.monto,onClose:function(){setQrData(null);}}):null,
    editItem?React.createElement(EditModal,{item:editItem,onSave:saveEdit,onClose:function(){setEditItem(null);},onDelete:deleteItem}):null,
    showPartic?React.createElement(ParticipantesModal,{amigos:amigos,onSave:savePartic,onClose:function(){setShowPartic(false);}}):null,

    React.createElement("div",{style:hdrStyle},
      React.createElement("div",null,
        React.createElement("p",{style:{margin:0,fontWeight:"bold",fontSize:15}},"Don Nicola Rotiseria"),
        React.createElement("div",{style:{display:"flex",alignItems:"center",gap:8}},
          React.createElement("p",{style:{margin:0,fontSize:11,color:"#a5b4fc"}},"Mesa 2 · "+amigos.length+" personas"),
          React.createElement("span",{style:{fontSize:10,color:"#6ee7b7",fontWeight:600}},VERSION)
        )
      ),
      React.createElement("div",{style:{display:"flex",gap:6,flexWrap:"wrap",justifyContent:"flex-end"}},
        sinAsignar.length>0?React.createElement("span",{style:{background:"#fbbf24",color:"#78350f",fontSize:11,fontWeight:"bold",padding:"4px 10px",borderRadius:99,whiteSpace:"nowrap",display:"inline-block"}},sinAsignar.length+" sin asignar"):null,
        React.createElement("button",{onClick:guardarManual,style:Object.assign({},btnHdr,savedOk?{background:"#10b981"}:{})},savedOk?"✓ Guardado":"💾 Guardar"),
        React.createElement("button",{onClick:function(){setShowPartic(true);},style:btnHdr},"👥 "+amigos.length),
        React.createElement("button",{onClick:function(){setView(function(v){return v==="split"?"resumen":"split";});},style:btnHdr},view==="split"?"Resumen":"Tabla")
      )
    ),

    view==="split"?renderTabla():renderResumen(),
    renderTotales()
  );
}
