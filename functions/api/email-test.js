// Synthetic-only email integration test. No patient submissions accepted.
const reply=(body,status=200)=>Response.json(body,{status,headers:{"Cache-Control":"no-store"}});
export async function onRequestPost({request,env}) {
  // A separate, private test key must be configured before this route works.
  if (!env.EMAIL_TEST_KEY || request.headers.get("Authorization") !== "Bearer "+env.EMAIL_TEST_KEY) return reply({error:"Not found"},404);
  const {MICROSOFT_CLIENT_ID:id,MICROSOFT_TENANT_ID:tenant,MICROSOFT_CLIENT_SECRET:secret,MICROSOFT_SENDER_EMAIL:sender,CONTACT_RECIPIENT_EMAIL:recipient}=env;
  const missing=["MICROSOFT_CLIENT_ID","MICROSOFT_TENANT_ID","MICROSOFT_CLIENT_SECRET","MICROSOFT_SENDER_EMAIL","CONTACT_RECIPIENT_EMAIL"].filter(name=>!env[name]);
  if (missing.length) return reply({error:"Configuration incomplete",missing},503);
  try {
    const token=await fetch("https://login.microsoftonline.com/"+encodeURIComponent(tenant)+"/oauth2/v2.0/token",{method:"POST",body:new URLSearchParams({client_id:id,client_secret:secret,scope:"https://graph.microsoft.com/.default",grant_type:"client_credentials"})});
    if(!token.ok) return reply({error:"Microsoft token request failed",status:token.status},502);
    const {access_token}=await token.json();
    if(!access_token) return reply({error:"Token unavailable"},502);
    const sent=await fetch("https://graph.microsoft.com/v1.0/users/"+encodeURIComponent(sender)+"/sendMail",{method:"POST",headers:{"Authorization":"Bearer "+access_token,"Content-Type":"application/json"},body:JSON.stringify({message:{subject:"Texas Orthopedic & Spine website email test",body:{contentType:"Text",content:"Synthetic integration test. No patient information is included."},toRecipients:[{emailAddress:{address:recipient}}]},saveToSentItems:true})});
    if(sent.status!==202) return reply({error:"Microsoft sendMail failed",status:sent.status},502);
    return reply({accepted:true});
  } catch {return reply({error:"Email service unavailable"},502);}
}
