/* Gestione commesse v2: impianti fisici, lavorazioni e prezziario per commessa. */
(() => {
  "use strict";
  const plantFields = ["distretto","idSap","denominazione","comune","indirizzo","latitudine","longitudine"];
  const columns = [["numeroProgressivoRiga","N."],["distretto","Distretto"],["idSap","ID SAP"],["denominazione","Denominazione Impianto"],["comune","Comune ubicazione Impianto"],["indirizzo","Via e civico di ubicazione Impianto"],["codiceVocePrezzo","Voce di Riferimento Elenco Prezzi"],["quantita","Quantità"],["frequenzaAnnua","Frequenza annua minima"],["tipologiaLavorazione","Tipologia di lavorazione / sfalcio"],["latitudine","Coordinate GPS Y / Latitudine"],["longitudine","Coordinate GPS X / Longitudine"],["unitaMisura","u.m."],["prezzoBase","Unitario Base d’asta"],["prezzoRibassato","RIBASSO / Prezzo unitario ribassato"],["totale","Totali"],["dataEsecuzione","Data esecuzione"],["oraEsecuzione","Ora esecuzione"],["operatoreNome","Operatore"],["note","Note"],["stato","Stato"]];
  const statuses=["DA FARE","FATTO","IN LAVORAZIONE","SOSPESO","DA VERIFICARE"];
  const state={commessa:null,plants:[],work:[],prices:[],operationalPlants:[],editing:"",saving:"",query:"",page:1,sort:"numeroProgressivoRiga",direction:1,priceEditing:"",clear:null,openRequestId:0};
  const money=new Intl.NumberFormat("it-IT",{style:"currency",currency:"EUR"});
  const esc=(v)=>String(v??"").replace(/[&<>'"]/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;","'":"&#39;",'"':"&quot;"}[c]));
  const norm=(v)=>String(v||"").trim().toLocaleLowerCase("it").normalize("NFD").replace(/[\u0300-\u036f]/g,"");
  const core=window.InreteWorkItemsV2;
  const coordinateTools=window.HeraCoordinateRepair;
  const num=core.parseNumber;
  const price=(code)=>core.resolvePriceItem(state.priceMap||state.prices,code);
  const discount=(p)=>num(p?.percentualeRibasso)??num(state.commessa?.percentualeRibassoGenerale)??0;
  const discounted=(p)=>core.calculateDiscountedPrice(p?.prezzoBase,state.commessa?.percentualeRibassoGenerale,p?.percentualeRibasso);
  const total=(w)=>core.calculateWorkItemTotal(w,{prezzoBase:w.prezzoBase,unitaMisura:w.unitaMisura,percentualeRibasso:w.percentualeRibasso},0);
  const subtotal=()=>core.calculateCompletedSubtotal(state.work);
  const commRef=()=>db.collection(getCommesseCollectionName()).doc(state.commessa.id);
  const server=()=>firebase.firestore.FieldValue.serverTimestamp();
  const actor=()=>({updatedAt:server(),updatedBy:currentUser?.uid||"",updatedByName:getOperatorDisplayName()});

  function needsOperationalRepair(){
    if(!state.work.length)return false;
    return state.work.some(work=>{const physicalPlantId=String(work.impiantoId||"").trim(),plant=state.plants.find(item=>String(item.id||"")===physicalPlantId);return !physicalPlantId||!matchingOperationalPlants(physicalPlantId,plant,[work]).length;});
  }
  async function load(options={}){
    const requestedCommessa=options.commessa||state.commessa;
    const requestedCommessaId=String(options.commessaId||requestedCommessa?.id||"").trim();
    const requestId=Number(options.requestId??state.openRequestId);
    if(!requestedCommessaId)return false;
    const isStale=()=>requestId!==state.openRequestId||String(state.commessa?.id||"")!==requestedCommessaId;
    const requestedRef=db.collection(getCommesseCollectionName()).doc(requestedCommessaId);
    const [ps,ws,prices,operational]=await Promise.all([
      requestedRef.collection("impiantiFisici").get(),
      requestedRef.collection("lavorazioni").get(),
      requestedRef.collection("prezziario").get(),
      requestedRef.collection("impianti").get()
    ]);
    if(isStale())return false;
    state.plants=ps.docs.map(d=>({id:d.id,...d.data()}));
    state.work=ws.docs.map(d=>({id:d.id,...d.data()}));
    state.prices=prices.docs.map(d=>({id:d.id,...d.data()}));
    state.operationalPlants=operational.docs.map(d=>({id:d.id,...d.data()}));
    state.priceMap=core.buildPriceMap(state.prices);
    // compatibilità: nessuna scrittura; gli impianti operativi diventano righe legacy solo in memoria
    if(!state.work.length){
      const cachedLegacy=getCommessaCachedImpianti(requestedCommessaId)||[];
      const legacy=state.operationalPlants.length?state.operationalPlants:cachedLegacy;
      const physicalById=new Map(state.plants.map(p=>[String(p.id||""),p]));
      state.plants=legacy.map((p,index)=>{
        const linkedId=String(p.physicalPlantId||p.id||"").trim();
        const physical=physicalById.get(linkedId)||{};
        const merged={...physical,...p};
        const id=linkedId||String(physical.id||`legacy_${index+1}`);
        return {...merged,id,legacy:true,numeroProgressivoImpianto:merged.numeroProgressivoImpianto??merged.numeroProgressivo??index+1,latitudine:merged.coordinateLatitudineOriginale??merged.latitudine??merged.gpsY,longitudine:merged.coordinateLongitudineOriginale??merged.longitudine??merged.gpsX};
      });
      state.work=state.plants.flatMap(p=>core.adaptLegacyPlantToWorkItems({...p,numeroProgressivoRiga:p.numeroProgressivoRiga??p.numeroProgressivo??p.numeroProgressivoImpianto,frequenzaAnnua:p.frequenzaAnnua||"",note:p.note||p.noteImpianto||""}));
    }
    // Risoluzione Firebase/JavaScript: la UI non legge mai risultati dalle formule xlsx.
    state.work=state.work.map(w=>core.enrichWorkItem(w,state.priceMap,requestedCommessa.percentualeRibassoGenerale));
    if(isStale())return false;
    if(options.autoRepair!==false&&!state.autoRepairing){
      const drift=operationalProjectionDrift();
      if(drift.length){state.autoRepairing=true;try{await commitOperations(drift.flatMap(item=>projectionOperations(requestedRef,item.targetIds,item.data,"management-auto-repair")));if(isStale())return false;const repaired=new Map(drift.flatMap(item=>item.targetIds.map(id=>[id,item.data])));state.operationalPlants=state.operationalPlants.map(item=>repaired.has(String(item.id||""))?{...item,...repaired.get(String(item.id||""))}:item);console.info(`[PlantRepair] riallineati ${drift.length} impianti operativi con le lavorazioni già salvate.`);}catch(error){if(!isStale())console.error("Riallineamento schede operative non riuscito:",error);}finally{if(!isStale())state.autoRepairing=false;}}
    }
    if(options.autoRepair!==false&&needsOperationalRepair()&&!state.autoRepairing){
      state.autoRepairing=true;
      try{
        const report=await synchronizeOperationalModel({debug:true,commessaId:requestedCommessaId,requestId});
        if(isStale())return false;
        console.info(`[PlantRepair] autoriparazione completata commessaId=${requestedCommessaId} impianti=${report.contatoreFinale}`);
        return await load({autoRepair:false,commessa:requestedCommessa,commessaId:requestedCommessaId,requestId});
      }catch(error){
        if(!isStale()){
          console.error("Autoriparazione collegamento impianti non riuscita:",error);
          const feedback=document.querySelector("#import-feedback");
          if(feedback)feedback.textContent=`Impianti importati, ma il collegamento con mappa ed elenco non è completo: ${error.message||error}. Premi “Ripara collegamento impianti”.`;
        }
      }finally{
        if(!isStale())state.autoRepairing=false;
      }
    }
    if(isStale())return false;
    render();
    syncOperationalStateToMainView();
    return true;
  }
  const clean=(v)=>String(v??"").trim().replace(/\s+/g," ");
  const coordinate=(value,min,max)=>{const parsed=num(String(value??"").trim().replace(",","."));return parsed!=null&&parsed>=min&&parsed<=max?parsed:null;};
  const coordinateDiagnosis=(row)=>coordinateTools.diagnose(row?.coordinateLatitudineOriginale??row?.latitudine,row?.coordinateLongitudineOriginale??row?.longitudine);
  const coordinateMeta=(diagnosis)=>({coordinateStatus:diagnosis.status,coordinateIssue:diagnosis.message,coordinateLatitudineOriginale:diagnosis.rawLatitude,coordinateLongitudineOriginale:diagnosis.rawLongitude});
  const hasCoordinateProblem=(row)=>coordinateDiagnosis(row).status!=="VALID";
  const plantKey=(row)=>row.impiantoId?`id:${clean(row.impiantoId)}`:clean(row.idSap)?`sap:${norm(row.idSap)}`:clean(row.indirizzo)?`address:${norm(row.denominazione)}|${norm(row.comune)}|${norm(row.indirizzo)}`:`gps:${norm(row.denominazione)}|${coordinate(row.latitudine,-90,90)}|${coordinate(row.longitudine,-180,180)}`;
  const stableId=(key)=>`matrix_${Array.from(key).reduce((h,c)=>Math.imul(31,h)+c.charCodeAt(0)|0,0).toString(36).replace("-","n")}`;
  const plantStatus=(items)=>core.derivePlantStatus(items.length?items:[{stato:"DA FARE"}]);
  const visibleOperationalItems=(items)=>{const source=Array.isArray(items)?items:[],pending=source.filter(item=>String(item?.stato||"").trim().toUpperCase()!=="FATTO");return pending.length?pending:source;};
  const operationalPayload=(plant,items,commessaId=state.commessa.id)=>{const status=plantStatus(items),doneCount=items.filter(w=>String(w.stato).toUpperCase()==="FATTO").length,visibleItems=visibleOperationalItems(items),gps=coordinateDiagnosis(plant);return {commessaId,physicalPlantId:plant.id,migrationSourceId:plant.migrationSourceId||plant.id,numeroProgressivo:plant.numeroProgressivoImpianto||null,distretto:plant.distretto||"",idSap:clean(plant.idSap),denominazione:clean(plant.denominazione),nome:clean(plant.denominazione),comune:clean(plant.comune),indirizzo:clean(plant.indirizzo),gpsY:gps.valid?gps.latitude:null,gpsX:gps.valid?gps.longitude:null,latitudine:gps.valid?gps.latitude:null,longitudine:gps.valid?gps.longitude:null,...coordinateMeta(gps),codicePrezzo:visibleItems.map(w=>clean(w.codiceVocePrezzo)).filter(Boolean).join("; "),tipologiaIntervento:visibleItems.map(w=>clean(w.tipologiaLavorazione)).filter(Boolean).join("; "),stato:status,statoGenerale:status,done:status==="FATTO",numeroLavorazioni:items.length,numeroLavorazioniFatte:doneCount,numeroLavorazioniDaFare:items.length-doneCount,...actor()};};
  const operationalIdentity=(row)=>{const sap=norm(row?.idSap||row?.idSAP);if(sap)return `sap:${sap}`;const name=norm(row?.denominazione||row?.nome),town=norm(row?.comune),address=norm(row?.indirizzo||row?.via||row?.descrizioneVia);return name||town||address?`place:${name}|${town}|${address}`:"";};
  const codeSignature=(value)=>[...new Set((Array.isArray(value)?value:[value]).flatMap(item=>String(item||"").split(/[|;,\r\n]+/)).map(norm).filter(Boolean))].sort().join("|");
  function matchingOperationalPlants(physicalPlantId,plant,items=[]){const id=String(physicalPlantId||"").trim(),identity=operationalIdentity(plant||items[0]);return state.operationalPlants.filter(item=>String(item.id||"")===id||String(item.physicalPlantId||"")===id||(identity&&operationalIdentity(item)===identity));}
  const operationalTargetIds=(physicalPlantId,plant,items=[])=>{const ids=matchingOperationalPlants(physicalPlantId,plant,items).map(item=>String(item.id||"").trim()).filter(Boolean);return [...new Set(ids.length?ids:[String(physicalPlantId||"").trim()].filter(Boolean))];};
  const timestampMs=(value)=>{if(!value)return 0;if(typeof value.toMillis==="function")return Number(value.toMillis())||0;if(typeof value.toDate==="function")return Number(value.toDate()?.getTime?.())||0;if(value instanceof Date)return value.getTime();return Number(value?.seconds||value?._seconds||0)*1000;};
  const isOperationalDone=(item)=>{const status=String(item?.stato||item?.statoGenerale||"").trim().toUpperCase(),flag=item?.done===true||["FATTO","DONE","COMPLETATO"].includes(status);return flag&&timestampMs(item?.doneAt)>=timestampMs(item?.resetAt);};
  function buildProjectionData(plant,items,matches=[],options={}){const data=operationalPayload(plant,items),completed=matches.find(isOperationalDone);if(options.reopen===true&&plantStatus(items)!=="FATTO"){Object.assign(data,{done:false,stato:"DA FARE",statoGenerale:"DA FARE",reopenedByManagement:true});if(completed)Object.assign(data,{resetAt:server(),resetBy:getOperatorDisplayName(),resetByUid:currentUser?.uid||""});}else if(options.reopen!==true&&completed)Object.assign(data,{done:true,stato:"FATTO",statoGenerale:"FATTO"});return data;}
  const changeIndexPayload=(impiantoId,source)=>({impiantoId,changedAt:server(),deleted:false,source,changedBy:currentUser?.uid||"",changedByName:getOperatorDisplayName()});
  function projectionOperations(ref,targetIds,data,source,operationalRef=ref.collection("impianti")){return targetIds.flatMap(id=>[{ref:operationalRef.doc(id),data},{ref:ref.collection("impiantoChangeIndex").doc(id),data:changeIndexPayload(id,source)}]);}
  function projectionComparable(row){return JSON.stringify([clean(row?.distretto),clean(row?.idSap),clean(row?.denominazione||row?.nome),clean(row?.comune),clean(row?.indirizzo||row?.via),coordinate(row?.gpsY??row?.latitudine,-90,90),coordinate(row?.gpsX??row?.longitudine,-180,180),codeSignature(row?.codicePrezzo),codeSignature(row?.tipologiaIntervento),Number(row?.numeroLavorazioni)||0,Number(row?.numeroLavorazioniFatte)||0,Number(row?.numeroLavorazioniDaFare)||0]);}
  function operationalProjectionDrift(){if(!state.work.length||state.work.every(item=>item.legacy))return [];const groups=new Map();state.work.forEach(work=>{const id=String(work.impiantoId||"").trim();if(!id)return;const items=groups.get(id)||[];items.push(work);groups.set(id,items);});const drift=[];groups.forEach((items,id)=>{const plant=state.plants.find(item=>String(item.id||"")===id)||items[0],matches=matchingOperationalPlants(id,plant,items);if(!matches.length)return;const baseData=operationalPayload({...plant,id},items),expectedCodes=codeSignature(visibleOperationalItems(items).map(item=>item.codiceVocePrezzo)),actualCodes=codeSignature(matches.map(item=>item.codicePrezzo)),maxCount=Math.max(0,...matches.map(item=>Number(item.numeroLavorazioni)||0)),countMismatch=matches.some(item=>Number(item.numeroLavorazioni)!==items.length),detailsMismatch=matches.some(item=>projectionComparable(item)!==projectionComparable(baseData)),reopen=items.length>1&&items.length>maxCount;if(countMismatch||actualCodes!==expectedCodes||detailsMismatch){const targetIds=operationalTargetIds(id,plant,items),data=buildProjectionData({...plant,id},items,matches,{reopen});drift.push({physicalPlantId:id,targetIds,data});}});return drift;}
  function syncOperationalStateToMainView(){const selected=typeof selectedCommessaId==="undefined"?"":String(selectedCommessaId||"").trim();if(selected!==String(state.commessa?.id||"").trim()||typeof renderImpiantiAfterRemoteSync!=="function")return false;renderImpiantiAfterRemoteSync(state.operationalPlants,{value:null});return true;}
  async function commitOperations(operations){let batches=0;for(let i=0;i<operations.length;i+=400){const batch=db.batch();operations.slice(i,i+400).forEach(op=>batch.set(op.ref,op.data,{merge:true}));await batch.commit();batches++;}return batches;}
  async function synchronizeOperationalModel(options={}){
    const requestedCommessaId=String(options.commessaId||state.commessa?.id||"").trim();
    const requestId=Number(options.requestId??state.openRequestId);
    if(!requestedCommessaId)throw new Error("Commessa non selezionata.");
    if(requestId!==state.openRequestId||String(state.commessa?.id||"")!==requestedCommessaId)throw new Error("Operazione annullata: la commessa attiva è cambiata.");
    const requestedRef=db.collection(getCommesseCollectionName()).doc(requestedCommessaId);
    const workItems=state.work.map(item=>({...item}));
    const plants=state.plants.map(item=>({...item}));
    const completedSubtotal=core.calculateCompletedSubtotal(workItems);
    const report={righeAnalizzate:workItems.length,impiantiCreati:0,impiantiRiutilizzati:0,lavorazioniCollegate:0,coordinateCorrette:0,errori:[],contatoreFinale:0,batchCompletati:0};
    const plantsById=new Map(plants.map(p=>[p.id,p])),groups=new Map();
    for(const work of workItems){let plant=plantsById.get(work.impiantoId);if(!plant){const key=plantKey(work);let id=stableId(key);plant=plantsById.get(id);if(!plant){plant={id,...Object.fromEntries(plantFields.map(f=>[f,work[f]])),commessaId:requestedCommessaId,migrationSourceId:key};plantsById.set(id,plant);report.impiantiCreati++;}work.impiantoId=id;report.lavorazioniCollegate++;}const list=groups.get(plant.id)||[];list.push(work);groups.set(plant.id,list);}
    const operations=[];let plantNumber=0,workDone=0;
    for(const [id,plant] of plantsById){const items=groups.get(id)||[];if(!items.length)continue;plantNumber++;if(!report.impiantiCreati||!String(id).startsWith("matrix_"))report.impiantiRiutilizzati++;const gps=coordinateDiagnosis(plant);if(gps.repaired)report.coordinateCorrette++;const status=plantStatus(items),done=items.filter(w=>String(w.stato).toUpperCase()==="FATTO").length;workDone+=done;const physical={...plant,commessaId:requestedCommessaId,latitudine:gps.valid?gps.latitude:plant.latitudine,longitudine:gps.valid?gps.longitude:plant.longitudine,...coordinateMeta(gps),statoGenerale:status,stato:status,numeroLavorazioni:items.length,numeroLavorazioniFatte:done,numeroLavorazioniDaFare:items.length-done,...actor()};delete physical.id;const matches=matchingOperationalPlants(id,plant,items),targetIds=operationalTargetIds(id,plant,items),projection=buildProjectionData({...plant,...physical,id},items,matches);operations.push({ref:requestedRef.collection("impiantiFisici").doc(id),data:physical},...projectionOperations(requestedRef,targetIds,projection,"management-full-repair",requestedRef.collection("impianti")));items.forEach(w=>operations.push({ref:requestedRef.collection("lavorazioni").doc(w.id),data:{impiantoId:id,commessaId:requestedCommessaId,stato:String(w.stato||"DA FARE").toUpperCase(),...actor()}}));}
    report.contatoreFinale=plantNumber;
    report.batchCompletati=await commitOperations(operations);
    const donePlants=[...groups].filter(([,items])=>plantStatus(items)==="FATTO").length;
    await requestedRef.set({impiantiCount:plantNumber,totalPlants:plantNumber,workItemsCount:workItems.length,impiantiFattiCount:donePlants,impiantiDaFareCount:plantNumber-donePlants,workItemsFattiCount:workDone,workItemsDaFareCount:workItems.length-workDone,completedSubtotal,subtotalCompleted:completedSubtotal,workItemsModelVersion:2,operationalModelSyncedAt:server(),...actor()},{merge:true});
    if(options.debug)console.info(`[PlantRepair] commessaId=${requestedCommessaId} plantsCreated=${report.impiantiCreati} plants=${plantNumber} workItemsLinked=${report.lavorazioniCollegate} orphanWorkItems=0 batches=${report.batchCompletati}`);
    return report;
  }
  async function verifyOperationalModel(expectedCount){const snapshot=await commRef().collection("impianti").get(),actualCount=snapshot.size,expected=Math.max(0,Number(expectedCount)||0);if(expected>0&&actualCount<expected)throw new Error(`Verifica non superata: nella lista operativa risultano ${actualCount} impianti su ${expected}.`);state.operationalPlants=snapshot.docs.map(d=>({id:d.id,...d.data()}));return actualCount;}
  async function repairImportedMatrixPlants(){if(!confirm("Questa operazione collegherà le righe importate agli impianti fisici utilizzati dalla mappa e dagli elenchi. Non verranno eliminate le lavorazioni esistenti."))return;const button=document.querySelector("#repair-imported-plants-btn"),feedback=document.querySelector("#import-feedback");button.disabled=true;button.textContent="Riparazione…";if(feedback)feedback.textContent="Ricarico i dati salvati e collego gli impianti alla lista operativa…";try{await load({autoRepair:false});const report=await synchronizeOperationalModel({debug:true}),verifiedCount=await verifyOperationalModel(report.contatoreFinale);await load({autoRepair:false});if(feedback)feedback.textContent=`Riparazione completata: ${verifiedCount} impianti presenti nella lista operativa.`;alert(`Riparazione completata\nRighe analizzate: ${report.righeAnalizzate}\nImpianti creati: ${report.impiantiCreati}\nImpianti riutilizzati: ${report.impiantiRiutilizzati}\nLavorazioni collegate: ${report.lavorazioniCollegate}\nCoordinate corrette: ${report.coordinateCorrette}\nErrori: ${report.errori.length}\nImpianti verificati nella lista operativa: ${verifiedCount}`);}catch(error){console.error("Riparazione collegamento impianti non riuscita:",error);const message=error?.message||String(error);if(feedback)feedback.textContent=`Riparazione non completata: ${message}`;alert(`Riparazione non completata\n${message}`);}finally{button.disabled=false;button.textContent="Ripara collegamento impianti";}}
  function joined(w){const plant=state.plants.find(p=>p.id===w.impiantoId)||{},row={...w};plantFields.forEach(field=>{if(plant[field]!==undefined)row[field]=plant[field];});const gps=coordinateDiagnosis(row);return {...row,latitudine:gps.valid?gps.latitude:row.latitudine,longitudine:gps.valid?gps.longitude:row.longitudine,...coordinateMeta(gps),coordinateProblem:gps.status!=="VALID"};}
  function rank(r,q){const a=[r.denominazione,r.idSap,r.comune,r.codiceVocePrezzo].map(norm);if(a[0].startsWith(q))return 1;if(a[1].startsWith(q))return 2;if(a[2].startsWith(q))return 3;if(a[3].startsWith(q))return 4;if(a[0].includes(q))return 5;if(norm(r.tipologiaLavorazione).includes(q))return 6;return Object.values(r).some(v=>norm(v).includes(q))?7:99;}
  function filtered(){const q=norm(document.querySelector("#impianti-management-search")?.value),f=document.querySelector("#impianti-status-filter")?.value||"all";return state.work.map(joined).map(r=>({r,k:q?rank(r,q):0})).filter(x=>x.k<99&&(!f||f==="all"||(f==="done"&&x.r.stato==="FATTO")||(f==="todo"&&x.r.stato==="DA FARE")||(f==="working"&&x.r.stato==="IN LAVORAZIONE")||(f==="suspended"&&x.r.stato==="SOSPESO")||(f==="without-price"&&num(x.r.prezzoRibassato)==null)||(f==="errors"&&(x.r.priceListLinkStatus==="MISSING"||hasCoordinateProblem(x.r)))||(f==="without-coordinates"&&!coordinateDiagnosis(x.r).valid))).sort((a,b)=>a.k-b.k||state.direction*String(a.r[state.sort]??"").localeCompare(String(b.r[state.sort]??""),"it",{numeric:true})).map(x=>x.r);}
  function render(){
    const done=state.work.filter(w=>w.stato==="FATTO").length,todo=state.work.filter(w=>w.stato==="DA FARE").length;
    const coordinateProblems=new Set(state.work.map(joined).filter(hasCoordinateProblem).map(r=>r.impiantoId||r.idSap||r.denominazione)).size;
    document.querySelector("#impianti-management-title").textContent="Gestione impianti e contabilità";
    document.querySelector("#impianti-management-meta").textContent=`${state.commessa.nome||"Commessa"} • Cod. ${state.commessa.codice||"—"}`;
    document.querySelector("#repair-imported-plants-btn")?.classList.toggle("hidden",!needsOperationalRepair());
    document.querySelector("#impianti-management-stats").innerHTML=`<span><b>${state.work.length}</b> righe</span><span class="is-done"><b>${done}</b> fatte</span><span><b>${todo}</b> da fare</span>${coordinateProblems?`<span class="coordinate-warning-stat"><b>${coordinateProblems}</b> problemi coordinate</span>`:""}<span><b>${money.format(subtotal())}</b> Subtotale lavorazioni fatte</span>`;
    const head=document.querySelector("#impianti-management-thead");head.innerHTML=`<tr>${columns.map(([f,l])=>`<th data-v2-sort="${f}">${esc(l)}${state.sort===f?(state.direction>0?" ↑":" ↓"):""}</th>`).join("")}<th>Azioni</th></tr>`;
    const rows=filtered(),pages=Math.max(1,Math.ceil(rows.length/100));state.page=Math.min(state.page,pages);document.querySelector("#impianti-management-tbody").innerHTML=rows.slice((state.page-1)*100,state.page*100).map(rowHtml).join("")||`<tr><td colspan="22" class="sheet-empty">Nessuna lavorazione trovata.</td></tr>`;
    document.querySelector("#impianti-management-pagination").innerHTML=`<button class="btn" data-v2-page="${state.page-1}" ${state.page===1?"disabled":""}>←</button><span>Pagina ${state.page} di ${pages} · ${rows.length} risultati</span><button class="btn" data-v2-page="${state.page+1}" ${state.page===pages?"disabled":""}>→</button>`;
  }
  function rowHtml(r){const edit=state.editing===r.id,gps=coordinateDiagnosis(r),problem=gps.status!=="VALID",warning=problem?`<span class="coordinate-problem-copy">⚠ ${esc(gps.message)}${gps.repaired?`<br>Originali: ${esc(gps.rawLatitude||"—")} / ${esc(gps.rawLongitude||"—")}`:""}</span>`:"";return `<tr data-v2-work="${esc(r.id)}" class="${problem?"coordinate-problem-row":""}">${columns.map(([f])=>{let v=r[f]??"";if(!edit){const economic=["unitaMisura","prezzoBase","prezzoRibassato","totale"].includes(f),missing=r.priceListLinkStatus==="MISSING"&&f==="codiceVocePrezzo"?`<span class="price-warning">Prezzo da verificare</span>`:"",coordinateCell=problem&&["latitudine","longitudine"].includes(f)?"coordinate-problem-cell":"";return `<td class="${economic?"calculated-cell economic-cell":coordinateCell}">${["prezzoBase","prezzoRibassato","totale"].includes(f)?(num(v)!=null?money.format(num(v)):"—"):(economic&&!v?"—":esc(v))}${f==="denominazione"?warning:""}${missing}</td>`;}if(["unitaMisura","prezzoBase","prezzoRibassato","totale","numeroProgressivoRiga"].includes(f))return `<td class="calculated-cell">${esc(v)}</td>`;if(f==="stato")return `<td><select data-v2-field="stato">${statuses.map(s=>`<option ${s===v?"selected":""}>${s}</option>`).join("")}</select></td>`;if(f==="codiceVocePrezzo")return `<td><input data-v2-field="${f}" list="price-codes" value="${esc(v)}"></td>`;const type=["quantita","frequenzaAnnua"].includes(f)?"number":f==="dataEsecuzione"?"date":f==="oraEsecuzione"?"time":"text";return `<td class="${problem&&["latitudine","longitudine"].includes(f)?"coordinate-problem-cell":""}"><input data-v2-field="${f}" type="${type}" ${["latitudine","longitudine"].includes(f)?'inputmode="decimal"':""} value="${esc(v)}">${f==="denominazione"?warning:""}</td>`}).join("")}<td class="sheet-actions">${edit?`<button class="btn btn-primary" data-v2-action="save" ${state.saving?"disabled":""}>${state.saving===r.id?"Salvataggio…":"Salva"}</button><button class="btn" data-v2-action="cancel">Annulla</button>`:`<button class="btn" data-v2-action="edit">Modifica</button><button class="btn" data-v2-action="duplicate">Duplica</button><button class="btn btn-danger" data-v2-action="delete">Elimina</button>`}<p class="row-feedback"></p></td></tr>`;}
async function saveRow(tr){if(state.saving)return;const old=state.work.find(w=>w.id===tr.dataset.v2Work);if(!old)return feedback(tr,"La lavorazione non è più disponibile. Riapri l’impianto e riprova.");const plant=state.plants.find(p=>p.id===old.impiantoId),physicalPlantId=String(plant?.id||old.impiantoId||"").trim();if(!old.legacy&&!physicalPlantId)return feedback(tr,"Il collegamento dell’impianto non è disponibile. Riapri la commessa e riprova.");let patch={};tr.querySelectorAll("[data-v2-field]").forEach(i=>patch[i.dataset.v2Field]=i.value.trim());if(!patch.denominazione)return feedback(tr,"Denominazione obbligatoria.");for(const f of ["quantita","frequenzaAnnua"])patch[f]=num(patch[f]);const gps=coordinateTools.diagnose(patch.latitudine,patch.longitudine);patch.latitudine=gps.valid?gps.latitude:patch.latitudine;patch.longitudine=gps.valid?gps.longitude:patch.longitudine;Object.assign(patch,coordinateMeta(gps));if(patch.quantita!=null&&patch.quantita<0)return feedback(tr,`Impianto n. ${old.numeroProgressivoRiga}: quantità non valida.`);const pr=price(patch.codiceVocePrezzo);if(patch.codiceVocePrezzo&&!pr)return feedback(tr,`Impianto n. ${old.numeroProgressivoRiga}: voce prezzo ${patch.codiceVocePrezzo} non riconosciuta.`);if(pr&&!old.priceOverride){patch.unitaMisura=pr.unitaMisura||"";patch.prezzoBase=num(pr.prezzoBase);patch.percentualeRibasso=discount(pr);patch.prezzoRibassato=discounted(pr)}patch.totale=total(patch);state.saving=old.id;render();try{const ppatch={};plantFields.forEach(f=>ppatch[f]=patch[f]);Object.assign(ppatch,coordinateMeta(gps));if(old.legacy){await commRef().collection("impianti").doc(old.id).set({distretto:patch.distretto,idSap:patch.idSap,denominazione:patch.denominazione,comune:patch.comune,indirizzo:patch.indirizzo,gpsY:gps.valid?gps.latitude:null,gpsX:gps.valid?gps.longitude:null,...coordinateMeta(gps),codicePrezzo:patch.codiceVocePrezzo,quantita:patch.quantita,frequenzaAnnua:patch.frequenzaAnnua,tipologiaIntervento:patch.tipologiaLavorazione,unitaMisura:patch.unitaMisura,prezzoBase:patch.prezzoBase,percentualeRibasso:patch.percentualeRibasso,prezzoRibassato:patch.prezzoRibassato,totale:patch.totale,stato:patch.stato,done:patch.stato==="FATTO",dataEsecuzione:patch.dataEsecuzione,oraEsecuzione:patch.oraEsecuzione,operatore:patch.operatoreNome,note:patch.note,...actor()},{merge:true});}else{const previousItems=state.work.filter(work=>String(work.impiantoId||"")===physicalPlantId),matches=matchingOperationalPlants(physicalPlantId,plant||old,previousItems),targetIds=operationalTargetIds(physicalPlantId,plant||old,previousItems),updatedPlant={...(plant||{}),...ppatch,id:physicalPlantId},updatedItems=previousItems.map(work=>work.id===old.id?{...work,...patch}:work),projection=buildProjectionData(updatedPlant,updatedItems,matches,{reopen:plantStatus(updatedItems)!=="FATTO"&&matches.some(isOperationalDone)}),batch=db.batch();batch.set(commRef().collection("impiantiFisici").doc(physicalPlantId),{...ppatch,commessaId:state.commessa.id,...actor()},{merge:true});batch.set(commRef().collection("lavorazioni").doc(old.id),{...Object.fromEntries(Object.entries(patch).filter(([field])=>!plantFields.includes(field))),commessaId:state.commessa.id,impiantoId:physicalPlantId,...actor()},{merge:true});projectionOperations(commRef(),targetIds,projection,"management-edit").forEach(operation=>batch.set(operation.ref,operation.data,{merge:true}));await batch.commit();const loaded=await load({autoRepair:false}),savedPlant=state.plants.find(item=>String(item.id||"")===physicalPlantId);if(!loaded||!savedPlant||operationalProjectionDrift().some(item=>item.physicalPlantId===physicalPlantId))throw new Error("Le modifiche sono state registrate, ma la scheda dell’impianto non risulta ancora aggiornata. Riapri la commessa.");}state.editing="";if(old.legacy)await load();}catch(e){feedback(tr,e.message||"Salvataggio non riuscito. Riprova.");}finally{state.saving="";}}
  const feedback=(tr,msg)=>{const e=tr?.querySelector(".row-feedback");if(e)e.textContent=msg;};
  async function add(){const name=prompt("Denominazione impianto:");if(!name)return;const maxP=Math.max(0,...state.plants.map(p=>num(p.numeroProgressivoImpianto)||0)),maxW=Math.max(0,...state.work.map(w=>num(w.numeroProgressivoRiga)||0));const p=commRef().collection("impiantiFisici").doc(),w=commRef().collection("lavorazioni").doc();await Promise.all([p.set({commessaId:state.commessa.id,numeroProgressivoImpianto:maxP+1,denominazione:name.trim(),distretto:"",idSap:"",comune:"",indirizzo:"",latitudine:null,longitudine:null,createdAt:server(),createdBy:currentUser?.uid||"",...actor()}),w.set({commessaId:state.commessa.id,impiantoId:p.id,numeroProgressivoRiga:maxW+1,codiceVocePrezzo:"",quantita:null,frequenzaAnnua:null,tipologiaLavorazione:"",unitaMisura:"",prezzoBase:null,prezzoRibassato:null,totale:null,stato:"DA FARE",priceOverride:false,createdAt:server(),createdBy:currentUser?.uid||"",...actor()})]);await load();state.editing=w.id;render();}
  const mobileCalculatedFields=new Set(["numeroProgressivoRiga","unitaMisura","prezzoBase","prezzoRibassato","totale"]);
  const mobileGroups=[
    ["Dati impianto",["numeroProgressivoRiga","distretto","idSap","denominazione","comune","indirizzo","latitudine","longitudine"]],
    ["Lavorazione",["codiceVocePrezzo","quantita","frequenzaAnnua","tipologiaLavorazione","unitaMisura","prezzoBase","prezzoRibassato","totale"]],
    ["Esecuzione",["dataEsecuzione","oraEsecuzione","operatoreNome","note","stato"]]
  ];
  let mobileReturnTo="home";
  let mobileGeocodeTimer=null;
  let mobileGeocodeRequestId=0;
  let mobileLocationRequestId=0;
  const mobileGeocodeCache=new Map();
  function mobileScreen(name){
    const home=document.querySelector("#commessa-mobile-management-home"),list=document.querySelector("#commessa-mobile-plant-list"),editor=document.querySelector("#commessa-mobile-plant-editor");
    [[home,"home"],[list,"list"],[editor,"editor"]].forEach(([element,key])=>{element?.classList.toggle("hidden",key!==name);element?.setAttribute("aria-hidden",String(key!==name));});
  }
  function mobileSummary(){
    const done=state.work.filter(w=>w.stato==="FATTO").length,todo=state.work.filter(w=>w.stato==="DA FARE").length;
    document.querySelector("#commessa-mobile-management-title").textContent=state.commessa?.nome||"Gestione commessa";
    document.querySelector("#commessa-mobile-management-meta").textContent=`Cod. ${state.commessa?.codice||"—"}`;
    document.querySelector("#commessa-mobile-management-stats").innerHTML=`<span><b>${state.plants.length}</b> impianti</span><span><b>${state.work.length}</b> lavorazioni</span><span class="is-done"><b>${done}</b> fatte</span><span><b>${todo}</b> da fare</span>`;
  }
  function showMobileHub(){
    const managementTitle=document.querySelector("#management-title");if(managementTitle)managementTitle.textContent="Gestione commessa";
    document.querySelector("#commesse-manage-list")?.classList.add("hidden");
    document.querySelector(".commesse-management-head")?.classList.add("hidden");
    document.querySelector(".commesse-management-search")?.classList.add("hidden");
    document.querySelector("#impianti-management-screen")?.classList.add("hidden");
    document.querySelector("#prezziario-management-screen")?.classList.add("hidden");
    const mobile=document.querySelector("#commessa-mobile-management");
    mobile?.classList.remove("hidden");mobile?.setAttribute("aria-hidden","false");
    mobileSummary();mobileScreen("home");mobileReturnTo="home";
  }
  function showAdvanced(){
    document.querySelector("#commessa-mobile-management")?.classList.add("hidden");
    document.querySelector("#impianti-management-screen")?.classList.remove("hidden");
    render();
  }
  function renderMobileList(){
    const q=norm(document.querySelector("#commessa-mobile-plant-search")?.value);
    const rows=state.work.map(joined).filter(r=>!q||rank(r,q)<99).sort((a,b)=>String(a.denominazione||"").localeCompare(String(b.denominazione||""),"it",{numeric:true}));
    const results=document.querySelector("#commessa-mobile-plant-results");if(!results)return;
    results.innerHTML=rows.map(r=>`<article class="commessa-mobile-plant-card"><div><span class="plant-status status-${String(r.stato||"").toLowerCase().replace(/\s+/g,"-")}">${esc(r.stato||"DA FARE")}</span><h4>${esc(r.denominazione||"Impianto senza nome")}</h4><p>${esc([r.comune,r.indirizzo].filter(Boolean).join(" · ")||"Ubicazione non indicata")}</p><small>${r.idSap?`ID SAP ${esc(r.idSap)} · `:""}${r.codiceVocePrezzo?`Voce ${esc(r.codiceVocePrezzo)}`:"Voce prezzo non indicata"}</small></div><button class="btn btn-primary" type="button" data-mobile-work-id="${esc(r.id)}">Modifica</button></article>`).join("")||'<p class="commessa-mobile-empty">Nessun impianto trovato.</p>';
  }
  function showMobileList(){mobileScreen("list");mobileReturnTo="list";renderMobileList();setTimeout(()=>document.querySelector("#commessa-mobile-plant-search")?.focus(),0);}
  function mobileInput(field,label,value,isNew){
    const calculated=mobileCalculatedFields.has(field),readonly=calculated?' readonly aria-readonly="true"':"";
    if(field==="stato")return `<label><span>${esc(label)}</span><select data-v2-field="${field}">${statuses.map(s=>`<option ${s===(value||"DA FARE")?"selected":""}>${s}</option>`).join("")}</select></label>`;
    const type=field==="numeroProgressivoRiga"?"text":["quantita","frequenzaAnnua","prezzoBase","prezzoRibassato","totale"].includes(field)?"number":field==="dataEsecuzione"?"date":field==="oraEsecuzione"?"time":"text";
    const list=field==="codiceVocePrezzo"?' list="commessa-mobile-price-codes"':"",required=field==="denominazione"?" required":"",decimal=["latitudine","longitudine","quantita"].includes(field)?' inputmode="decimal"':"";
    const shown=isNew&&field==="numeroProgressivoRiga"?"Automatico":value??"";
    const dataAttribute=calculated?`data-mobile-display-field="${field}"`:`data-v2-field="${field}"`;
    return `<label class="${calculated?"is-calculated":""}"><span>${esc(label)}${field==="denominazione"?' <b aria-hidden="true">*</b>':""}</span><input ${dataAttribute} type="${type}" value="${esc(shown)}"${readonly}${list}${required}${decimal}></label>`;
  }
  function mobileAddressFromGeocode(data){
    const address=data?.address||{};
    const comune=clean(address.city||address.town||address.village||address.municipality||address.city_district||address.county||"");
    const road=clean(address.road||address.residential||address.pedestrian||address.living_street||address.square||address.track||address.path||address.cycleway||address.footway||address.locality||address.hamlet||"");
    const civic=clean(address.house_number||"");
    return {comune,indirizzo:clean([road,civic].filter(Boolean).join(" "))};
  }
  async function reverseGeocodeMobileCoordinates(latitude,longitude){
    const key=`${Number(latitude).toFixed(6)},${Number(longitude).toFixed(6)}`;
    if(mobileGeocodeCache.has(key))return mobileGeocodeCache.get(key);
    const url=`https://nominatim.openstreetmap.org/reverse?format=jsonv2&lat=${encodeURIComponent(latitude)}&lon=${encodeURIComponent(longitude)}&zoom=18&addressdetails=1&accept-language=it`;
    const response=await fetch(url,{headers:{Accept:"application/json"}});
    if(!response.ok)throw new Error(`Geocodifica non disponibile (${response.status})`);
    const result=mobileAddressFromGeocode(await response.json());
    mobileGeocodeCache.set(key,result);
    return result;
  }
  function mobileGeocodeStatus(form,message){
    const status=form?.querySelector("#commessa-mobile-geocode-status");
    if(status)status.textContent=message;
  }
  function canAutofillMobileAddress(input){
    if(!input||input.dataset.mobileManualValue==="true")return false;
    const current=clean(input.value),generated=clean(input.dataset.mobileGeocodeValue);
    return !current||Boolean(generated&&current===generated);
  }
  function setMobileGeocodeValue(input,value){
    if(!input||!value||!canAutofillMobileAddress(input))return false;
    input.value=value;
    input.dataset.mobileGeocodeValue=value;
    input.dataset.mobileManualValue="false";
    return true;
  }
  async function autofillMobileAddress(form){
    if(!form||form.id!=="commessa-mobile-plant-form")return;
    const latitude=form.querySelector('[data-v2-field="latitudine"]')?.value;
    const longitude=form.querySelector('[data-v2-field="longitudine"]')?.value;
    const gps=coordinateTools.diagnose(latitude,longitude);
    if(!gps.valid){form.dataset.mobileGeocodeKey="";mobileGeocodeStatus(form,"Inserisci latitudine e longitudine valide per compilare automaticamente Comune e Via.");return;}
    const comuneInput=form.querySelector('[data-v2-field="comune"]'),indirizzoInput=form.querySelector('[data-v2-field="indirizzo"]');
    if(!canAutofillMobileAddress(comuneInput)&&!canAutofillMobileAddress(indirizzoInput)){mobileGeocodeStatus(form,"Comune e Via sono già compilati e restano modificabili.");return;}
    const key=`${gps.latitude},${gps.longitude}`;
    if(form.dataset.mobileGeocodeKey===key)return;
    form.dataset.mobileGeocodeKey=key;
    const requestId=++mobileGeocodeRequestId;
    mobileGeocodeStatus(form,"Ricerca automatica di Comune e Via…");
    try{
      const result=await reverseGeocodeMobileCoordinates(gps.latitude,gps.longitude);
      if(requestId!==mobileGeocodeRequestId||form.dataset.mobileGeocodeKey!==key)return;
      const comuneAdded=setMobileGeocodeValue(comuneInput,result.comune),indirizzoAdded=setMobileGeocodeValue(indirizzoInput,result.indirizzo);
      mobileGeocodeStatus(form,comuneAdded||indirizzoAdded?"Comune e Via compilati automaticamente. Puoi modificarli prima di salvare.":"Indirizzo non trovato: inserisci Comune e Via manualmente.");
    }catch(error){
      if(requestId!==mobileGeocodeRequestId)return;
      console.warn("Compilazione automatica indirizzo non riuscita:",error);
      form.dataset.mobileGeocodeKey="";
      mobileGeocodeStatus(form,"Compilazione automatica non disponibile: puoi inserire Comune e Via manualmente.");
    }
  }
  function scheduleMobileAddressAutofill(form){
    clearTimeout(mobileGeocodeTimer);
    mobileGeocodeTimer=setTimeout(()=>void autofillMobileAddress(form),900);
  }
  function mobileLocationErrorMessage(error){
    if(error?.code===1)return "Non è stato possibile accedere alla posizione. Consenti la localizzazione, verifica che il GPS sia attivo e riprova.";
    if(error?.code===2)return "Posizione non disponibile. Verifica che il GPS del telefono sia attivo e riprova.";
    if(error?.code===3)return "Rilevamento della posizione scaduto. Spostati in un punto con più segnale e riprova.";
    return "Non è stato possibile rilevare la posizione. Verifica il GPS e riprova.";
  }
  function acquireMobileCurrentPosition(form){
    const button=form?.querySelector("#commessa-mobile-current-location");
    if(!form||!button)return;
    if(!navigator.geolocation){mobileGeocodeStatus(form,"La posizione automatica non è disponibile su questo dispositivo.");return;}
    const requestId=++mobileLocationRequestId;
    button.disabled=true;button.textContent="Rilevamento posizione…";
    mobileGeocodeStatus(form,"Rilevamento GPS in corso…");
    navigator.geolocation.getCurrentPosition(position=>{
      if(requestId!==mobileLocationRequestId)return;
      const latitude=Number(position?.coords?.latitude),longitude=Number(position?.coords?.longitude);
      const gps=coordinateTools.diagnose(latitude,longitude);
      if(!gps.valid){button.disabled=false;button.textContent="📍 Usa la mia posizione";mobileGeocodeStatus(form,"Il telefono ha restituito coordinate non valide. Riprova.");return;}
      const latitudeInput=form.querySelector('[data-v2-field="latitudine"]'),longitudeInput=form.querySelector('[data-v2-field="longitudine"]');
      if(latitudeInput)latitudeInput.value=Number(gps.latitude).toFixed(6);
      if(longitudeInput)longitudeInput.value=Number(gps.longitude).toFixed(6);
      form.dataset.mobileGeocodeKey="";
      button.disabled=false;button.textContent="✓ Posizione acquisita";
      void autofillMobileAddress(form);
    },error=>{
      if(requestId!==mobileLocationRequestId)return;
      button.disabled=false;button.textContent="📍 Usa la mia posizione";
      mobileGeocodeStatus(form,mobileLocationErrorMessage(error));
    },{enableHighAccuracy:true,timeout:15000,maximumAge:0});
  }
  function ensureMobileAddWorkButton(form){
    let button=document.querySelector("#commessa-mobile-add-work");
    if(button||!form)return button;
    button=document.createElement("button");button.id="commessa-mobile-add-work";button.className="btn commessa-mobile-add-work hidden";button.type="button";button.textContent="＋ Nuova lavorazione sullo stesso impianto";
    const feedback=form.querySelector("#commessa-mobile-plant-feedback");form.insertBefore(button,feedback||form.querySelector(".commessa-mobile-form-actions"));
    return button;
  }
  function showMobileEditor(workId="",requestedMode=""){
    const source=workId?joined(state.work.find(w=>w.id===workId)||{}):{stato:"DA FARE"},mode=requestedMode||(workId?"edit":"add"),isNewPlant=mode==="add",isNewWork=mode==="add-work";
    const row=isNewWork?{...source,numeroProgressivoRiga:"",codiceVocePrezzo:"",unitaMisura:"",prezzoBase:null,prezzoRibassato:null,totale:null,dataEsecuzione:"",oraEsecuzione:"",operatoreNome:"",stato:"DA FARE"}:source;
    mobileReturnTo=isNewPlant?"home":"list";mobileScreen("editor");
    const form=document.querySelector("#commessa-mobile-plant-form");clearTimeout(mobileGeocodeTimer);mobileGeocodeRequestId++;mobileLocationRequestId++;form.dataset.mobileGeocodeKey="";form.dataset.v2Work=workId;form.dataset.mobileMode=mode;form.dataset.sourceWorkId=isNewWork?workId:"";
    document.querySelector("#commessa-mobile-editor-eyebrow").textContent=isNewPlant?"NUOVO IMPIANTO":isNewWork?"NUOVA LAVORAZIONE":"MODIFICA IMPIANTO";
    document.querySelector("#commessa-mobile-editor-title").textContent=isNewPlant?"Aggiungi impianto":isNewWork?`Nuova lavorazione · ${row.denominazione||"Impianto"}`:row.denominazione||"Modifica impianto";
    document.querySelector("#commessa-mobile-plant-feedback").textContent="";
    const addWorkButton=ensureMobileAddWorkButton(form);addWorkButton?.classList.toggle("hidden",mode!=="edit");
    const saveButton=document.querySelector("#commessa-mobile-plant-save");if(saveButton)saveButton.textContent=isNewWork?"Salva nuova lavorazione":isNewPlant?"Salva impianto":"Salva modifiche";
    const labels=new Map(columns);
    const fieldsHost=document.querySelector("#commessa-mobile-plant-fields");
    fieldsHost.innerHTML=mobileGroups.map(([heading,fields])=>`<fieldset><legend>${heading}</legend>${fields.map(field=>mobileInput(field,labels.get(field),row[field],isNewPlant||isNewWork)).join("")}</fieldset>`).join("")+`<datalist id="commessa-mobile-price-codes">${state.prices.map(p=>`<option value="${esc(p.codiceVoce)}">${esc(p.descrizione||"")}</option>`).join("")}</datalist>`;
    fieldsHost.querySelector("fieldset")?.insertAdjacentHTML("beforeend",'<div class="commessa-mobile-current-location"><button id="commessa-mobile-current-location" class="btn" type="button">📍 Usa la mia posizione</button><p id="commessa-mobile-geocode-status" class="muted" aria-live="polite">Inserisci le coordinate GPS oppure usa la posizione del telefono per compilare automaticamente Comune e Via. I campi resteranno modificabili.</p></div>');
    setTimeout(()=>document.querySelector('[data-v2-field="denominazione"]')?.focus(),0);
  }
  async function createMobilePlant(form){
    const patch={};form.querySelectorAll("[data-v2-field]:not([readonly])").forEach(input=>patch[input.dataset.v2Field]=input.value.trim());
    if(!patch.denominazione)return feedback(form,"La denominazione dell’impianto è obbligatoria.");
    for(const field of ["quantita","frequenzaAnnua"])patch[field]=num(patch[field]);
    if(patch.quantita!=null&&patch.quantita<0)return feedback(form,"La quantità non può essere negativa.");
    const gps=coordinateTools.diagnose(patch.latitudine,patch.longitudine);patch.latitudine=gps.valid?gps.latitude:patch.latitudine;patch.longitudine=gps.valid?gps.longitude:patch.longitudine;Object.assign(patch,coordinateMeta(gps));
    const pr=price(patch.codiceVocePrezzo);if(patch.codiceVocePrezzo&&!pr)return feedback(form,`La voce prezzo ${patch.codiceVocePrezzo} non è presente nel prezziario.`);
    const economic=pr?{unitaMisura:pr.unitaMisura||"",prezzoBase:num(pr.prezzoBase),percentualeRibasso:discount(pr),prezzoRibassato:discounted(pr),priceListLinkStatus:"LINKED"}:{unitaMisura:"",prezzoBase:null,percentualeRibasso:null,prezzoRibassato:null,priceListLinkStatus:"EMPTY"};
    Object.assign(patch,economic,{totale:total({...patch,...economic}),stato:"DA FARE",dataEsecuzione:"",oraEsecuzione:"",operatoreNome:""});
    const maxP=Math.max(0,...state.plants.map(p=>num(p.numeroProgressivoImpianto)||0)),maxW=Math.max(0,...state.work.map(w=>num(w.numeroProgressivoRiga)||0));
    const p=commRef().collection("impiantiFisici").doc(),w=commRef().collection("lavorazioni").doc(),plant={};plantFields.forEach(field=>plant[field]=patch[field]??"");
    const button=document.querySelector("#commessa-mobile-plant-save");button.disabled=true;button.textContent="Salvataggio…";
    try{
      const plantDocument={...plant,...coordinateMeta(gps),commessaId:state.commessa.id,numeroProgressivoImpianto:maxP+1,createdAt:server(),createdBy:currentUser?.uid||"",...actor()},workDocument={...patch,commessaId:state.commessa.id,impiantoId:p.id,numeroProgressivoRiga:maxW+1,priceOverride:false,createdAt:server(),createdBy:currentUser?.uid||"",...actor()},projection=buildProjectionData({...plantDocument,id:p.id},[{id:w.id,...workDocument}],[],{reopen:true}),batch=db.batch();
      batch.set(p,plantDocument);batch.set(w,workDocument);projectionOperations(commRef(),[p.id],projection,"management-new-plant").forEach(operation=>batch.set(operation.ref,operation.data,{merge:true}));await batch.commit();
      const loaded=await load({autoRepair:false}),saved=loaded&&state.plants.some(item=>item.id===p.id)&&state.work.some(item=>item.id===w.id&&item.stato==="DA FARE")&&state.operationalPlants.some(item=>item.id===p.id&&item.done===false&&String(item.stato||item.statoGenerale||"")==="DA FARE");if(!saved)throw new Error("Il nuovo impianto è stato registrato, ma non risulta ancora nell’elenco Da fare. Riapri la commessa.");
      showMobileHub();
    }catch(error){feedback(form,error?.message||"Salvataggio non riuscito. Riprova.");}
    finally{button.disabled=false;button.textContent="Salva impianto";}
  }
  async function createMobileWork(form){
    const source=state.work.find(work=>work.id===form.dataset.sourceWorkId);if(!source)return feedback(form,"La lavorazione originale non è più disponibile. Riapri l’impianto e riprova.");
    const physicalPlantId=String(source.impiantoId||source.physicalPlantId||"").trim();if(!physicalPlantId)return feedback(form,"Il collegamento dell’impianto non è disponibile. Riapri la commessa e riprova.");
    const previousItems=state.work.filter(work=>String(work.impiantoId||"")===physicalPlantId),plant=state.plants.find(item=>String(item.id||"")===physicalPlantId)||source,matches=matchingOperationalPlants(physicalPlantId,plant,previousItems),targetIds=operationalTargetIds(physicalPlantId,plant,previousItems);
    const patch={};form.querySelectorAll("[data-v2-field]:not([readonly])").forEach(input=>patch[input.dataset.v2Field]=input.value.trim());
    if(!patch.denominazione)return feedback(form,"La denominazione dell’impianto è obbligatoria.");
    if(!patch.codiceVocePrezzo)return feedback(form,"Seleziona la nuova voce dell’elenco prezzi.");
    for(const field of ["quantita","frequenzaAnnua"])patch[field]=num(patch[field]);
    if(patch.quantita!=null&&patch.quantita<0)return feedback(form,"La quantità non può essere negativa.");
    const gps=coordinateTools.diagnose(patch.latitudine,patch.longitudine);patch.latitudine=gps.valid?gps.latitude:patch.latitudine;patch.longitudine=gps.valid?gps.longitude:patch.longitudine;Object.assign(patch,coordinateMeta(gps));
    const pr=price(patch.codiceVocePrezzo);if(!pr)return feedback(form,`La voce prezzo ${patch.codiceVocePrezzo} non è presente nel prezziario.`);
    const economic={unitaMisura:pr.unitaMisura||"",prezzoBase:num(pr.prezzoBase),percentualeRibasso:discount(pr),prezzoRibassato:discounted(pr),priceListLinkStatus:"LINKED"};Object.assign(patch,economic,{totale:total({...patch,...economic}),stato:"DA FARE",dataEsecuzione:"",oraEsecuzione:"",operatoreNome:""});
    const maxW=Math.max(0,...state.work.map(work=>num(work.numeroProgressivoRiga)||0)),ref=commRef().collection("lavorazioni").doc(),button=document.querySelector("#commessa-mobile-plant-save");button.disabled=true;button.textContent="Salvataggio…";
    try{
      const workDocument={...patch,commessaId:state.commessa.id,impiantoId:physicalPlantId,numeroProgressivoRiga:maxW+1,priceOverride:false,createdAt:server(),createdBy:currentUser?.uid||"",...actor()},plantPatch={};plantFields.forEach(field=>plantPatch[field]=patch[field]??plant[field]??"");Object.assign(plantPatch,coordinateMeta(gps));const updatedPlant={...plant,...plantPatch,id:physicalPlantId},plantItems=[...previousItems,{id:ref.id,...workDocument}],projection=buildProjectionData(updatedPlant,plantItems,matches,{reopen:true}),batch=db.batch();
      batch.set(commRef().collection("impiantiFisici").doc(physicalPlantId),{...plantPatch,commessaId:state.commessa.id,...actor()},{merge:true});batch.set(ref,workDocument);projectionOperations(commRef(),targetIds,projection,"management-new-work").forEach(operation=>batch.set(operation.ref,operation.data,{merge:true}));await batch.commit();
      const loaded=await load({autoRepair:false}),operational=matchingOperationalPlants(physicalPlantId,updatedPlant,plantItems),saved=loaded&&state.work.some(work=>work.id===ref.id&&String(work.impiantoId||"")===physicalPlantId&&work.stato==="DA FARE")&&operational.length&&targetIds.every(id=>operational.some(item=>String(item.id||"")===id&&Number(item.numeroLavorazioni)===plantItems.length&&item.done===false&&String(item.stato||item.statoGenerale||"")==="DA FARE"&&codeSignature(item.codicePrezzo).includes(norm(patch.codiceVocePrezzo))));if(!saved)throw new Error("La nuova lavorazione è stata registrata, ma l’impianto non risulta ancora nell’elenco Da fare. Riapri la commessa.");
      mobileSummary();showMobileList();document.querySelector("#commessa-mobile-plant-results")?.insertAdjacentHTML("afterbegin",'<p class="commessa-mobile-save-success" role="status">✅ Nuova lavorazione salvata. L’impianto è tornato nell’elenco Da fare.</p>');
    }catch(error){feedback(form,error?.message||"Salvataggio della nuova lavorazione non riuscito. Riprova.");}
    finally{button.disabled=false;button.textContent="Salva nuova lavorazione";}
  }
  async function saveMobilePlant(form){
    if(form.dataset.mobileMode==="add")return createMobilePlant(form);
    if(form.dataset.mobileMode==="add-work")return createMobileWork(form);
    state.editing=form.dataset.v2Work;const button=document.querySelector("#commessa-mobile-plant-save");button.disabled=true;button.textContent="Salvataggio…";
    await saveRow(form);button.disabled=false;button.textContent="Salva modifiche";
    if(!state.editing){mobileSummary();showMobileList();}
  }
  function openPrices(){document.querySelector("#impianti-management-screen").classList.add("hidden");document.querySelector("#prezziario-management-screen").classList.remove("hidden");document.querySelector("#prezziario-meta").textContent=`${state.commessa.nome} • ${state.prices.length} voci`;document.querySelector("#general-discount").value=((num(state.commessa.percentualeRibassoGenerale)??0.01)*100).toFixed(2);renderPrices();}
  function renderPrices(){const q=norm(document.querySelector("#price-search")?.value);const rows=state.prices.filter(p=>!q||norm(`${p.codiceVoce} ${p.descrizione}`).includes(q)).sort((a,b)=>(num(a.numeroProgressivo)||0)-(num(b.numeroProgressivo)||0));document.querySelector("#price-list-tbody").innerHTML=rows.map(p=>{const edit=state.priceEditing===p.id;return `<tr data-price-id="${esc(p.id)}">${["numeroProgressivo","descrizione","codiceVoce","unitaMisura","prezzoBase","prezzoRibassato","percentualeRibasso","note"].map(f=>edit&&!(["numeroProgressivo","prezzoRibassato"].includes(f))?`<td><input data-price-field="${f}" type="${["prezzoBase","percentualeRibasso"].includes(f)?"number":"text"}" step="0.01" value="${esc(f==="percentualeRibasso"&&num(p[f])!=null?num(p[f])*100:p[f]??"")}"></td>`:`<td class="${f==="prezzoRibassato"?"calculated-cell":""}">${["prezzoBase","prezzoRibassato"].includes(f)&&num(p[f])!=null?money.format(num(p[f])):f==="percentualeRibasso"&&num(p[f])!=null?`${num(p[f])*100}%`:esc(p[f]??"")}</td>`).join("")}<td class="sheet-actions">${edit?`<button class="btn btn-primary" data-price-action="save">Salva</button><button class="btn" data-price-action="cancel">Annulla</button>`:`<button class="btn" data-price-action="edit">Modifica</button><button class="btn" data-price-action="duplicate">Duplica</button><button class="btn btn-danger" data-price-action="delete">Elimina</button>`}</td></tr>`}).join("")||`<tr><td colspan="9">Nessuna voce nel prezziario.</td></tr>`;}
  async function savePrice(tr){const old=state.prices.find(p=>p.id===tr.dataset.priceId),patch={};tr.querySelectorAll("[data-price-field]").forEach(i=>patch[i.dataset.priceField]=i.value.trim());patch.codiceVoce=patch.codiceVoce.toUpperCase();patch.prezzoBase=num(patch.prezzoBase);patch.percentualeRibasso=patch.percentualeRibasso===""?null:num(patch.percentualeRibasso)/100;if(!patch.codiceVoce)return alert("Il codice voce è obbligatorio.");if(state.prices.some(p=>p.id!==old.id&&norm(p.codiceVoce)===norm(patch.codiceVoce)))return alert(`Voce prezziario ${patch.codiceVoce}: codice già presente.`);patch.prezzoRibassato=discounted(patch);const linked=state.work.filter(w=>norm(w.codiceVocePrezzo)===norm(old.codiceVoce)&&!w.priceOverride);if(linked.length&&!confirm(`La modifica della voce ${old.codiceVoce} aggiornerà tutte le righe collegate. Continuare?`))return;const batch=db.batch();batch.set(commRef().collection("prezziario").doc(old.id),{...patch,...actor()},{merge:true});linked.forEach(w=>batch.set(commRef().collection("lavorazioni").doc(w.id),{codiceVocePrezzo:patch.codiceVoce,unitaMisura:patch.unitaMisura,prezzoBase:patch.prezzoBase,percentualeRibasso:patch.percentualeRibasso??num(state.commessa.percentualeRibassoGenerale)??0.01,prezzoRibassato:patch.prezzoRibassato,totale:total({...w,...patch,codiceVocePrezzo:patch.codiceVoce}),...actor()},{merge:true}));await batch.commit();state.priceEditing="";await load();renderPrices();}
  async function addPrice(copy){const max=Math.max(0,...state.prices.map(p=>num(p.numeroProgressivo)||0)),ref=commRef().collection("prezziario").doc();await ref.set({commessaId:state.commessa.id,numeroProgressivo:max+1,codiceVoce:copy?`${copy.codiceVoce}-COPIA`:"",descrizione:copy?.descrizione||"",unitaMisura:copy?.unitaMisura||"",prezzoBase:copy?.prezzoBase??null,percentualeRibasso:copy?.percentualeRibasso??null,prezzoRibassato:copy?.prezzoRibassato??null,note:copy?.note||"",createdAt:server(),createdBy:currentUser?.uid||"",...actor()});await load();state.priceEditing=ref.id;renderPrices();}
  function sheetStyle(ws,widths){ws.views=[{state:"frozen",ySplit:1}];ws.autoFilter={from:{row:1,column:1},to:{row:1,column:widths.length}};ws.columns=widths.map(width=>({width}));const h=ws.getRow(1);h.font={bold:true,color:{argb:"FFFFFFFF"}};h.fill={type:"pattern",pattern:"solid",fgColor:{argb:"FF166534"}};h.alignment={vertical:"middle",wrapText:true};}
  async function download(buffer,name){const blob=new Blob([buffer],{type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"}),a=document.createElement("a");a.href=URL.createObjectURL(blob);a.download=name;a.click();setTimeout(()=>URL.revokeObjectURL(a.href),1000);}
  const safe=()=>String(state.commessa.nome||"COMMESSA").normalize("NFD").replace(/[\u0300-\u036f]/g,"").replace(/[^a-z0-9]+/gi,"_").toUpperCase();const day=()=>new Date().toISOString().slice(0,10);
  async function exportWorkbook(pricesOnly=false,template=false){const wb=new ExcelJS.Workbook();if(!pricesOnly){const ws=wb.addWorksheet("Matrice impianti");ws.addRow(columns.map(c=>c[1]));if(template){ws.addRow(["ESEMPIO - NON IMPORTARE","Nord","SAP-001","Impianto esempio","Bologna","Via Roma 1","A1",100,1,"Sfalcio",44.5,11.3,"mq",80,79.2,7920,"","","","Riga dimostrativa","DA FARE"]);}else state.work.sort((a,b)=>(num(a.numeroProgressivoRiga)||0)-(num(b.numeroProgressivoRiga)||0)).forEach((w,i)=>{const r=joined(w),row=ws.addRow(columns.map(([f])=>["dataEsecuzione","oraEsecuzione","operatoreNome"].includes(f)&&w.stato!=="FATTO"?"":r[f]??""));row.getCell(13).value={formula:`IFERROR(VLOOKUP(G${row.number},'Elenco prezzi'!$C:$F,2,FALSE),"")`,result:r.unitaMisura||""};row.getCell(14).value={formula:`IFERROR(VLOOKUP(G${row.number},'Elenco prezzi'!$C:$F,3,FALSE),"")`,result:num(r.prezzoBase)||0};row.getCell(15).value={formula:`IFERROR(VLOOKUP(G${row.number},'Elenco prezzi'!$C:$F,4,FALSE),"")`,result:num(r.prezzoRibassato)||0};row.getCell(16).value={formula:`IF(OR(G${row.number}="",O${row.number}=""),"",IF(M${row.number}="AC",O${row.number},H${row.number}*O${row.number}))`,result:num(r.totale)||0};});const subrow=ws.addRow([]);subrow.getCell(15).value="Subtotale lavorazioni FATTE";subrow.getCell(16).value={formula:`SUMIF(U2:U${Math.max(2,subrow.number-1)},"FATTO",P2:P${Math.max(2,subrow.number-1)})`,result:subtotal()};sheetStyle(ws,[7,14,14,30,22,32,24,12,16,28,16,16,10,18,18,18,15,12,20,30,18]);ws.getColumn(14).numFmt=ws.getColumn(15).numFmt=ws.getColumn(16).numFmt='€ #,##0.00';}
    const ps=wb.addWorksheet("Elenco prezzi");ps.addRow(["N.","Descrizione tipologia attività","Tipo Attività / Codice voce","u.m.","Unitario Base d’asta","Prezzo unitario ribassato","Percentuale ribasso","Note"]);const source=template?[{numeroProgressivo:1,descrizione:"Esempio attività",codiceVoce:"A1",unitaMisura:"mq",prezzoBase:80,percentualeRibasso:null,note:"Riga di esempio"}]:state.prices;source.forEach(p=>{const row=ps.addRow([p.numeroProgressivo||"",p.descrizione||"",p.codiceVoce||"",p.unitaMisura||"",p.prezzoBase??"",p.prezzoRibassato??discounted(p)??"",p.percentualeRibasso??"",p.note||""]);if(template)row.getCell(6).value={formula:`IF(E${row.number}="","",E${row.number}*(1-$K$2))`,result:discounted(p)||79.2};});ps.getCell("J1").value="Percentuale ribasso generale";ps.getCell("K2").value=num(state.commessa.percentualeRibassoGenerale)??0.01;ps.getCell("K2").numFmt="0.00%";sheetStyle(ps,[7,45,24,10,20,22,20,35]);if(template){const ins=wb.addWorksheet("ISTRUZIONI");ins.addRows([["ISTRUZIONI"],["Campi obbligatori: denominazione impianto; codice voce e quantità per calcolare il totale."],["Non importare la riga contrassegnata ESEMPIO - NON IMPORTARE."],["Per AC il totale coincide con il prezzo ribassato; negli altri casi è quantità × prezzo ribassato."]]);ins.columns=[{width:110}];}const buffer=await wb.xlsx.writeBuffer();return download(buffer,`${template?"MODELLO_":pricesOnly?"PREZZIARIO_":"CONTABILITA_"}${safe()}_${day()}.xlsx`);}
  const aliases={numeroProgressivoRiga:["n","numero"],distretto:["distretto"],idSap:["idsap"],denominazione:["denominazioneimpianto","denominazione"],comune:["comuneubicazioneimpianto","comune"],indirizzo:["viaecivicodiubicazioneimpianto","indirizzo","viaecivico"],codiceVocePrezzo:["vocediriferimentoelencoprezzi","codicevoce","codiceprezzo","tipoattivitacodicevoce"],quantita:["quantita"],frequenzaAnnua:["frequenzaannuaminima","frequenzaannua"],tipologiaLavorazione:["tipologiadilavorazionesfalcio","tipologialavorazione","descrizionetipologiaattivita"],latitudine:["coordinategpsylatitudine","latitudine","gpsy"],longitudine:["coordinategpsxlongitudine","longitudine","gpsx"],coordinateUnica:["coordinategps","coordinate","coordinates","gps"],unitaMisura:["um","unitadimisura"],prezzoBase:["unitariobasedasta","prezzobase"],prezzoRibassato:["ribassoprezzounitarioribassato","prezzoribassato"],percentualeRibasso:["percentualeribasso"],note:["note"],stato:["stato"]};
  const key=v=>norm(v).replace(/[^a-z0-9]/g,"");function mapped(row,f){const obj={};Object.entries(row).forEach(([k,v])=>obj[key(k)]=v);return (aliases[f]||[]).map(key).map(k=>obj[k]).find(v=>v!==undefined)??"";}
  async function importFile(file,pricesMode){if(!file)return;const wb=XLSX.read(await file.arrayBuffer(),{type:"array"}),rows=XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]],{defval:""}).filter(r=>!Object.values(r).some(v=>norm(v).includes("esempio - non importare")));if(!rows.length)return alert("Il file non contiene righe importabili.");if(pricesMode){const parsed=rows.map((r,i)=>({numeroProgressivo:num(mapped(r,"numeroProgressivoRiga"))||i+1,descrizione:mapped(r,"tipologiaLavorazione"),codiceVoce:String(mapped(r,"codiceVocePrezzo")).trim().toUpperCase(),unitaMisura:mapped(r,"unitaMisura"),prezzoBase:num(mapped(r,"prezzoBase")),percentualeRibasso:mapped(r,"percentualeRibasso")===""?null:(num(mapped(r,"percentualeRibasso"))>1?num(mapped(r,"percentualeRibasso"))/100:num(mapped(r,"percentualeRibasso"))),note:mapped(r,"note")}));const duplicates=parsed.filter((p,i)=>parsed.findIndex(x=>norm(x.codiceVoce)===norm(p.codiceVoce))!==i),missing=parsed.filter(p=>!p.codiceVoce||p.prezzoBase==null||!p.unitaMisura);if(!confirm(`Anteprima prezziario\nVoci: ${parsed.length}\nCodici duplicati: ${duplicates.length}\nPrezzi o u.m. mancanti: ${missing.length}\n\nI codici esistenti verranno aggiornati. Continuare?`))return;const batch=db.batch();parsed.filter(p=>p.codiceVoce).forEach(p=>{const old=state.prices.find(x=>norm(x.codiceVoce)===norm(p.codiceVoce)),ref=old?commRef().collection("prezziario").doc(old.id):commRef().collection("prezziario").doc();batch.set(ref,{...p,commessaId:state.commessa.id,prezzoRibassato:discounted(p),...actor()},{merge:true});});await batch.commit();await load();renderPrices();return;}
    if(!state.prices.length&&!confirm("Questa commessa non possiede ancora un prezziario. Importa prima il prezziario per compilare automaticamente prezzi e totali.\n\nOK: importa comunque gli impianti. Annulla: importa prima il prezziario."))return;const parsed=rows.map(r=>({...Object.fromEntries(columns.map(([f])=>[f,mapped(r,f)])),coordinateUnica:mapped(r,"coordinateUnica")})).map((r,i)=>{const gps=coordinateTools.diagnose(r.latitudine||r.coordinateUnica,r.longitudine);return {...r,numeroProgressivoRiga:num(r.numeroProgressivoRiga)||Math.max(0,...state.work.map(w=>num(w.numeroProgressivoRiga)||0))+i+1,quantita:num(r.quantita),frequenzaAnnua:num(r.frequenzaAnnua),latitudine:gps.valid?gps.latitude:(r.latitudine||r.coordinateUnica),longitudine:gps.valid?gps.longitude:r.longitudine,...coordinateMeta(gps),stato:String(r.stato||"DA FARE").toUpperCase()};});let valid=0,errors=[],coordinateRepaired=0,coordinateInvalid=0;parsed.forEach(r=>{if(!r.denominazione)errors.push(`Impianto n. ${r.numeroProgressivoRiga}: denominazione obbligatoria.`);else valid++;if(r.codiceVocePrezzo&&!price(r.codiceVocePrezzo))errors.push(`Impianto n. ${r.numeroProgressivoRiga}: la voce ${r.codiceVocePrezzo} non è presente nel prezziario.`);if(r.quantita==null)errors.push(`Impianto n. ${r.numeroProgressivoRiga}: quantità mancante, totale non calcolato.`);const gps=coordinateDiagnosis(r);if(gps.repaired)coordinateRepaired++;else if(!gps.valid)coordinateInvalid++;});if(!confirm(`Anteprima importazione\nFile: ${file.name}\nCommessa: ${state.commessa.nome}\nTotale righe: ${parsed.length}\nRighe importabili: ${valid}\nCoordinate corrette automaticamente: ${coordinateRepaired}\nCoordinate da verificare: ${coordinateInvalid}\nSegnalazioni: ${errors.length}\n\nImportare tutte le righe con denominazione?`))return;for(const r of parsed.filter(x=>x.denominazione)){const gps=coordinateDiagnosis(r);let plant=state.plants.find(p=>(r.idSap&&norm(p.idSap)===norm(r.idSap))||(!r.idSap&&norm(`${p.denominazione}|${p.comune}|${p.indirizzo}`)===norm(`${r.denominazione}|${r.comune}|${r.indirizzo}`)));if(!plant){const ref=commRef().collection("impiantiFisici").doc();plant={id:ref.id,...Object.fromEntries(plantFields.map(f=>[f,r[f]])),...coordinateMeta(gps),commessaId:state.commessa.id,numeroProgressivoImpianto:Math.max(0,...state.plants.map(p=>num(p.numeroProgressivoImpianto)||0))+1};await ref.set({...plant,createdAt:server(),createdBy:currentUser?.uid||"",...actor()});state.plants.push(plant);}else if(gps.rawLatitude||gps.rawLongitude){const coordinatePatch={latitudine:gps.valid?gps.latitude:r.latitudine,longitudine:gps.valid?gps.longitude:r.longitudine,...coordinateMeta(gps)};await commRef().collection("impiantiFisici").doc(plant.id).set({...coordinatePatch,...actor()},{merge:true});Object.assign(plant,coordinatePatch);}const pr=price(r.codiceVocePrezzo),econ=pr?{unitaMisura:pr.unitaMisura,prezzoBase:num(pr.prezzoBase),percentualeRibasso:discount(pr),prezzoRibassato:discounted(pr),priceListLinkStatus:"LINKED"}:{unitaMisura:"",prezzoBase:null,percentualeRibasso:null,prezzoRibassato:null,priceListLinkStatus:r.codiceVocePrezzo?"MISSING":"EMPTY"};await commRef().collection("lavorazioni").add({...r,...coordinateMeta(gps),...econ,totale:total({...r,...econ}),impiantoId:plant.id,commessaId:state.commessa.id,priceOverride:false,createdAt:server(),createdBy:currentUser?.uid||"",...actor()});}await load({autoRepair:false});const syncReport=await synchronizeOperationalModel({debug:true}),verifiedCount=await verifyOperationalModel(syncReport.contatoreFinale);await load({autoRepair:false});document.querySelector("#import-feedback").textContent=`${valid} righe importate, ${verifiedCount} impianti verificati nella lista operativa. Coordinate corrette: ${coordinateRepaired}. Da verificare in giallo: ${coordinateInvalid}. ${errors.length} altre segnalazioni: ${errors.slice(0,3).join(" ")}`;}
  async function openClear(commessa){state.clear={commessa,type:"",step:1,counts:null};const modal=document.querySelector("#clear-commessa-modal");modal.classList.remove("hidden");document.querySelector("#clear-dialog-copy").textContent=`Seleziona quali dati vuoi eliminare dalla commessa ${commessa.nome}. L’operazione è irreversibile.`;document.querySelector("#clear-options").innerHTML=[["PLANTS_AND_WORK_ITEMS","Elimina impianti e lavorazioni","Cancellazione completa: impianti, lavorazioni, stati FATTO, date, ore, operatori, note, notifiche e code offline. Il prezziario resterà disponibile."],["PRICE_LIST","Elimina elenco prezzi","Le lavorazioni resteranno disponibili con i valori economici storici e saranno da verificare."],["ALL","Elimina impianti e prezziario","Cancellazione completa di impianti, lavorazioni, registrazioni FATTO e voci del prezziario."]].map(x=>`<label class="clear-option"><input type="radio" name="clear-type" value="${x[0]}"><span><strong>${x[1]}</strong><small>${x[2]}</small></span></label>`).join("");document.querySelector("#clear-summary").classList.add("hidden");document.querySelector("#clear-continue").classList.remove("hidden");document.querySelector("#clear-continue").disabled=true;document.querySelector("#clear-confirm").classList.add("hidden");}
  async function clearContinue(){const type=document.querySelector('[name="clear-type"]:checked')?.value;if(!type)return;state.clear.type=type;const c=state.clear.commessa,ref=db.collection(getCommesseCollectionName()).doc(c.id);const [p,w,pr,evidence,notes]=await Promise.all([ref.collection("impiantiFisici").get(),ref.collection("lavorazioni").get(),ref.collection("prezziario").get(),ref.collection("fattoVisualEvidence").get(),ref.collection("noteCommessa").get()]);state.clear.counts={plants:p.size,work:w.size,prices:pr.size,evidence:evidence.size,notes:notes.size};const x=state.clear.counts;document.querySelector("#clear-summary").textContent=type==="PLANTS_AND_WORK_ITEMS"?`ATTENZIONE: stai per eliminare definitivamente ${x.plants} impianti, ${x.work} lavorazioni e tutte le registrazioni FATTO collegate alla commessa ${c.nome}. Date, ore, operatori, note, notifiche e code offline non saranno recuperabili. Il prezziario resterà disponibile. Continuare?`:type==="PRICE_LIST"?`Stai per eliminare ${x.prices} voci dal prezziario della commessa ${c.nome}. Impianti e lavorazioni resteranno disponibili. Continuare?`:`ATTENZIONE: stai per eliminare definitivamente ${x.plants} impianti, ${x.work} lavorazioni, tutte le registrazioni FATTO e ${x.prices} voci dal prezziario della commessa ${c.nome}. Continuare?`;document.querySelector("#clear-summary").classList.remove("hidden");document.querySelector("#clear-options").classList.add("hidden");document.querySelector("#clear-continue").classList.add("hidden");document.querySelector("#clear-confirm").classList.remove("hidden");}
  async function removeSubcollection(ref,col){while(true){const snapshot=await ref.collection(col).limit(400).get();if(snapshot.empty)break;const batch=db.batch();snapshot.docs.forEach(doc=>batch.delete(doc.ref));await batch.commit();}}
  async function removeRootRecords(collectionName,commessaId){while(true){const snapshot=await db.collection(collectionName).where("commessaId","==",commessaId).limit(400).get();if(snapshot.empty)break;const batch=db.batch();snapshot.docs.forEach(doc=>batch.delete(doc.ref));await batch.commit();}}
  function clearLocalPlantTraces(commessaId){
    const cleanKey=(storageKey)=>{try{const parsed=JSON.parse(localStorage.getItem(storageKey)||"[]");const rows=Array.isArray(parsed)?parsed:[];const filtered=rows.filter(item=>String(item?.commessaId||item?.payload?.commessaId||"")!==String(commessaId));localStorage.setItem(storageKey,JSON.stringify(filtered));return filtered;}catch(_){localStorage.removeItem(storageKey);return[];}};
    const pending=cleanKey("heraPendingImpiantoActions");cleanKey("heraPendingOfflineMutations");cleanKey("heraWhazzupPendingDone");const sheet=cleanKey("heraPendingSheetExports");
    if(typeof pendingImpiantoActions!=="undefined")pendingImpiantoActions=pending;
    if(typeof pendingSheetExports!=="undefined")pendingSheetExports=sheet;
    if(typeof fattoVisualEvidenceByImpianto!=="undefined")fattoVisualEvidenceByImpianto.clear();
    if(typeof commessaSheetSyncTimers!=="undefined"){const timer=commessaSheetSyncTimers.get(commessaId);if(timer)clearTimeout(timer);commessaSheetSyncTimers.delete(commessaId);}
  }
  async function clearConfirm(){
    const b=document.querySelector("#clear-confirm");if(b.disabled)return;b.disabled=true;b.textContent="Eliminazione completa…";
    const {commessa:c,type,counts}=state.clear,ref=db.collection(getCommesseCollectionName()).doc(c.id),keepAuditLog=type==="PRICE_LIST",log=keepAuditLog?ref.collection("clearOperations").doc():null;
    try{
      if(log)await log.set({clearOperationId:log.id,commessaId:c.id,clearType:type,deletedPlantsCount:0,deletedWorkItemsCount:0,deletedPriceItemsCount:0,requestedAt:server(),requestedByUid:currentUser?.uid||"",requestedByName:getOperatorDisplayName(),status:"RUNNING",errorMessage:""});
      if(type!=="PRICE_LIST"){
        for(const collectionName of ["lavorazioni","impiantiFisici","impianti","fattoVisualEvidence","noteCommessa","clearOperations"])await removeSubcollection(ref,collectionName);
        for(const collectionName of ["appNotifications","activityLogs","sheetExportQueue"])await removeRootRecords(collectionName,c.id);
        clearLocalPlantTraces(c.id);
      }
      if(type!=="PLANTS_AND_WORK_ITEMS")await removeSubcollection(ref,"prezziario");
      if(type==="PRICE_LIST"){const ws=await ref.collection("lavorazioni").get();for(let i=0;i<ws.docs.length;i+=400){const batch=db.batch();ws.docs.slice(i,i+400).forEach(d=>batch.set(d.ref,{priceListLinkStatus:"MISSING",economicVerificationStatus:"DA VERIFICARE",...actor()},{merge:true}));await batch.commit();}}
      const removeField=firebase.firestore.FieldValue.delete(),flags={};
      if(type!=="PRICE_LIST")Object.assign(flags,{excelModelVersion:2,workItemsModelVersion:2,impiantiCount:0,totalPlants:0,workItemsCount:0,impiantiFattiCount:0,impiantiDaFareCount:0,workItemsFattiCount:0,workItemsDaFareCount:0,completedSubtotal:0,subtotalCompleted:0,nextImpiantoNumber:1,firstDoneAt:removeField,firstDoneDateKey:removeField,lastDoneAt:removeField,lastDoneDateKey:removeField,lastResetAt:removeField,lastResetDateKey:removeField,operationalModelSyncedAt:removeField,lastClearOperationId:removeField,lastClearAt:removeField,lastClearBy:removeField});
      if(type!=="PLANTS_AND_WORK_ITEMS")Object.assign(flags,{priceListVersion:2,priceItemsCount:0});
      await ref.set(flags,{merge:true});
      if(log)await log.set({deletedPlantsCount:0,deletedWorkItemsCount:0,deletedPriceItemsCount:counts.prices,completedAt:server(),status:"COMPLETED",errorMessage:""},{merge:true});
      if(type!=="PRICE_LIST"){state.plants=[];state.work=[];state.operationalPlants=[];}
      closeClear();await api.open(c);
      alert(type==="PLANTS_AND_WORK_ITEMS"?"Cancellazione completa eseguita. Non rimangono impianti, lavorazioni, stati FATTO, date, ore, operatori, note o notifiche della commessa. Il prezziario è stato mantenuto.":type==="PRICE_LIST"?"Elenco prezzi eliminato correttamente. Gli impianti e le lavorazioni sono stati mantenuti.":"Cancellazione completa eseguita. Impianti, lavorazioni, registrazioni FATTO e prezziario sono stati eliminati.");
    }catch(e){if(log)await log.set({completedAt:server(),status:"FAILED",errorMessage:e.message||String(e)},{merge:true}).catch(()=>{});document.querySelector("#clear-feedback").textContent=`Operazione non completata: ${e.message}. Ricarica i conteggi e riprova.`;}finally{b.disabled=false;b.textContent="Conferma eliminazione";}
  }
  function closeClear(){document.querySelector("#clear-commessa-modal").classList.add("hidden");document.querySelector("#clear-options").classList.remove("hidden");state.clear=null;}
  async function migrateInrete(){
    if(typeof canManageData!=="function"||!canManageData())throw new Error("Migrazione riservata agli amministratori.");
    const report=await core.migrateInreteCommesseToWorkItemsV2({db,collectionName:getCommesseCollectionName(),currentUser,isAdmin:true,operatorName:getOperatorDisplayName()});
    if(state.commessa)await load();
    return report;
  }
  async function openMobileHub(commessa){
    const opened=await api.open(commessa);if(!opened)return false;showMobileHub();return true;
  }
  const api={repairImportedMatrixPlants,synchronizeOperationalModel,migrateInreteCommesseToWorkItemsV2:migrateInrete,calculations:{normalizePriceCode:core.normalizePriceCode,resolvePriceItem:core.resolvePriceItem,calculateDiscountedPrice:core.calculateDiscountedPrice,calculateWorkItemTotal:core.calculateWorkItemTotal,calculateCompletedSubtotal:core.calculateCompletedSubtotal},async open(commessa){const requestedCommessaId=String(commessa?.id||"").trim();if(!requestedCommessaId)return false;const requestId=++state.openRequestId;state.commessa=commessa;managementCommessaId=requestedCommessaId;document.querySelector("#commesse-manage-list")?.classList.add("hidden");document.querySelector(".commesse-management-head")?.classList.add("hidden");document.querySelector(".commesse-management-search")?.classList.add("hidden");document.querySelector("#prezziario-management-screen")?.classList.add("hidden");const screen=document.querySelector("#impianti-management-screen");screen.classList.remove("hidden");if(core.isInreteCommessa(commessa)&&Number(commessa.inreteMigrationVersion)<2&&typeof canManageData==="function"&&canManageData()){try{await migrateInrete();}catch(error){console.error("Adeguamento automatico commessa INRETE non riuscito:",error);}}if(requestId!==state.openRequestId||String(state.commessa?.id||"")!==requestedCommessaId)return false;return load({commessa,commessaId:requestedCommessaId,requestId});},openPrices,openClear,exportWorkbook};window.AccountingV2=api;
  document.addEventListener("click",async e=>{const button=e.target.closest("button");if(!button)return;const intercept=["download-excel-template-btn","export-all-impianti-btn","add-management-impianto-btn","open-prezziario-btn","close-prezziario-btn","add-price-item-btn","download-price-template-btn","export-price-list-btn","save-general-discount-btn","clear-dialog-close","clear-cancel","clear-continue","clear-confirm","import-btn","repair-imported-plants-btn"].includes(button.id)||button.dataset.v2Action||button.dataset.priceAction||button.dataset.v2Page||button.dataset.v2Sort;if(!intercept)return;e.preventDefault();e.stopImmediatePropagation();if(button.id==="repair-imported-plants-btn")return repairImportedMatrixPlants();if(button.id==="import-btn")return state.pendingFile&&importFile(state.pendingFile,false);if(button.id==="download-excel-template-btn")return exportWorkbook(false,true);if(button.id==="export-all-impianti-btn")return exportWorkbook();if(button.id==="add-management-impianto-btn")return add();if(button.id==="open-prezziario-btn")return openPrices();if(button.id==="close-prezziario-btn"){document.querySelector("#prezziario-management-screen").classList.add("hidden");document.querySelector("#impianti-management-screen").classList.remove("hidden");return;}if(button.id==="add-price-item-btn")return addPrice();if(button.id==="download-price-template-btn")return exportWorkbook(true,true);if(button.id==="export-price-list-btn")return exportWorkbook(true);if(button.id==="save-general-discount-btn"){const d=num(document.querySelector("#general-discount").value);if(d==null||d<0||d>100)return alert("Percentuale ribasso non valida.");await commRef().set({percentualeRibassoGenerale:d/100,...actor()},{merge:true});state.commessa.percentualeRibassoGenerale=d/100;return alert("Ribasso generale salvato.");}if(button.id==="clear-dialog-close"||button.id==="clear-cancel")return closeClear();if(button.id==="clear-continue")return clearContinue();if(button.id==="clear-confirm")return clearConfirm();if(button.dataset.v2Page){state.page=Number(button.dataset.v2Page);return render();}if(button.dataset.v2Sort){state.direction=state.sort===button.dataset.v2Sort?-state.direction:1;state.sort=button.dataset.v2Sort;return render();}const tr=button.closest("tr");if(button.dataset.v2Action==="edit"){state.editing=tr.dataset.v2Work;return render();}if(button.dataset.v2Action==="cancel"){state.editing="";return render();}if(button.dataset.v2Action==="save")return saveRow(tr);if(button.dataset.v2Action==="delete"){if(confirm("Eliminare questa lavorazione?")){const w=state.work.find(x=>x.id===tr.dataset.v2Work);await (w.legacy?commRef().collection("impianti"):commRef().collection("lavorazioni")).doc(w.id).delete();await load();}return;}if(button.dataset.v2Action==="duplicate"){const w=state.work.find(x=>x.id===tr.dataset.v2Work),ref=commRef().collection("lavorazioni").doc();await ref.set({...w,id:undefined,legacy:undefined,numeroProgressivoRiga:Math.max(0,...state.work.map(x=>num(x.numeroProgressivoRiga)||0))+1,createdAt:server(),createdBy:currentUser?.uid||"",...actor()});await load();return;}if(button.dataset.priceAction==="edit"){state.priceEditing=tr.dataset.priceId;return renderPrices();}if(button.dataset.priceAction==="cancel"){state.priceEditing="";return renderPrices();}if(button.dataset.priceAction==="save")return savePrice(tr);const p=state.prices.find(x=>x.id===tr.dataset.priceId);if(button.dataset.priceAction==="duplicate")return addPrice(p);if(button.dataset.priceAction==="delete"&&confirm(`Eliminare la voce ${p.codiceVoce}? Le lavorazioni manterranno gli importi storici.`)){await commRef().collection("prezziario").doc(p.id).delete();const linked=state.work.filter(w=>norm(w.codiceVocePrezzo)===norm(p.codiceVoce));for(const w of linked)await commRef().collection("lavorazioni").doc(w.id).set({priceListLinkStatus:"MISSING",economicVerificationStatus:"DA VERIFICARE",...actor()},{merge:true});await load();renderPrices();}},true);
  document.addEventListener("change",e=>{if(e.target.matches('[name="clear-type"]'))document.querySelector("#clear-continue").disabled=false;if(e.target.id==="price-file"){e.stopImmediatePropagation();void importFile(e.target.files[0],true);}if(e.target.id==="excel-file"){e.stopImmediatePropagation();state.pendingFile=e.target.files[0];document.querySelector("#import-btn").disabled=!state.pendingFile;}},true);
  document.addEventListener("input",e=>{if(e.target.id==="price-search")renderPrices();if(e.target.id==="impianti-management-search"){clearTimeout(state.timer);state.timer=setTimeout(()=>{state.page=1;render()},250);}if(e.target.id==="commessa-mobile-plant-search")renderMobileList();const form=e.target.closest?.("#commessa-mobile-plant-form");if(!form)return;if(e.target.matches('[data-v2-field="comune"],[data-v2-field="indirizzo"]')){e.target.dataset.mobileManualValue="true";delete e.target.dataset.mobileGeocodeValue;}if(e.target.matches('[data-v2-field="latitudine"],[data-v2-field="longitudine"]')){form.dataset.mobileGeocodeKey="";const locationButton=form.querySelector("#commessa-mobile-current-location");if(locationButton&&!locationButton.disabled)locationButton.textContent="📍 Usa la mia posizione";scheduleMobileAddressAutofill(form);}},true);
  api.openMobileHub=openMobileHub;
  api.showMobileHub=showMobileHub;
  document.addEventListener("click",event=>{
    const button=event.target.closest("button");if(!button)return;
    if(button.id==="commessa-mobile-management-back"){event.preventDefault();closeManagementPanel();return;}
    if(button.id==="commessa-mobile-editor-back"||button.id==="commessa-mobile-plant-cancel"){event.preventDefault();mobileReturnTo==="list"?showMobileList():showMobileHub();return;}
    if(button.id==="commessa-mobile-current-location"){event.preventDefault();acquireMobileCurrentPosition(button.form);return;}
    if(button.id==="commessa-mobile-add-work"){event.preventDefault();const form=document.querySelector("#commessa-mobile-plant-form");showMobileEditor(form?.dataset.v2Work||"","add-work");return;}
    if(button.dataset.mobileWorkId){event.preventDefault();showMobileEditor(button.dataset.mobileWorkId);return;}
    const action=button.dataset.commessaMobileAction;if(!action)return;event.preventDefault();
    if(action==="home")return showMobileHub();
    if(action==="add")return showMobileEditor();
    if(action==="edit")return showMobileList();
    if(action==="advanced")return showAdvanced();
    if(action==="import"){showAdvanced();const card=document.querySelector("#impianti-import-card");card?.classList.remove("hidden");card?.scrollIntoView({behavior:"smooth",block:"start"});return;}
    if(action==="export")return void exportWorkbook();
    if(action==="prices"){document.querySelector("#commessa-mobile-management")?.classList.add("hidden");return openPrices();}
  });
  document.addEventListener("submit",event=>{if(event.target.id!=="commessa-mobile-plant-form")return;event.preventDefault();void saveMobilePlant(event.target);});
})();
