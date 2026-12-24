/* 🖼️ HEIC/HEIF → JPEG — يعمل في الخلفية على الجهاز نفسه؛ لا تُرسل الصورة إلى أي مكان.
   Managed & Designed by Eng. MAJID ALRAMIMI */
let L=null;const MX=2400;
async function lib(){if(L)return L;importScripts("https://cdn.jsdelivr.net/npm/libheif-js@1.23.7/libheif-wasm/libheif-bundle.js");let x=self.libheif;if(typeof x==="function")x=await x();if(x&&x.ready)await x.ready;L=x;return L}
self.onmessage=async e=>{const d=e.data||{};const id=d.id;try{const H=await lib();const imgs=new H.HeifDecoder().decode(new Uint8Array(d.buf));if(!imgs||!imgs.length)throw new Error("empty");
  const im=imgs[0];const w=im.get_width(),h=im.get_height();if(!w||!h)throw new Error("size");
  const px=await new Promise((ok,no)=>im.display({data:new Uint8ClampedArray(w*h*4),width:w,height:h},r=>r?ok(r):no(new Error("decode"))));
  if(typeof OffscreenCanvas!=="undefined"){const c=new OffscreenCanvas(w,h);c.getContext("2d").putImageData(new ImageData(px.data,w,h),0,0);let s=c;const k=Math.min(1,MX/Math.max(w,h));
    if(k<1){s=new OffscreenCanvas(Math.round(w*k),Math.round(h*k));const g=s.getContext("2d");g.imageSmoothingQuality="high";g.drawImage(c,0,0,s.width,s.height)}
    const blob=await s.convertToBlob({type:"image/jpeg",quality:.9});self.postMessage({id,blob});return}
  self.postMessage({id,w,h,data:px.data.buffer},[px.data.buffer])}
 catch(err){self.postMessage({id,err:String(err&&err.message||err).slice(0,120)})}};
