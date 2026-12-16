/* 247 website analytics: page views only, no IP or personal data stored. */
(()=> {
  const host=location.hostname.toLowerCase();
  const siteId=host==="loto.vieclamhp247.com"?"loto":host==="vieclamhp247.com"?"jobs":null;
  if(!siteId || document.visibilityState==="hidden") return;
  const endpoint="https://dwugmvuzmsclqxqlsldz.supabase.co/functions/v1/site-analytics-247";
  const publishableKey="sb_publishable_iDAzLmHQC4wOVBFWoelfwA_ERQgGjrJ";
  fetch(endpoint,{
    method:"POST",
    headers:{"Content-Type":"application/json","apikey":publishableKey},
    body:JSON.stringify({siteId}),
    keepalive:true,
    cache:"no-store"
  }).catch(()=>{});
})();