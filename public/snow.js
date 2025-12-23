setInterval(()=>{
  const s=document.createElement("div");
  s.innerText="❄";
  s.style.position="fixed";
  s.style.left=Math.random()*100+"vw";
  s.style.top="-10px";
  s.style.fontSize="20px";
  s.style.animation="fall 5s linear";
  document.body.appendChild(s);
  setTimeout(()=>s.remove(),5000);
},300);

const style=document.createElement("style");
style.innerHTML=`@keyframes fall{to{transform:translateY(110vh)}}`;
document.head.appendChild(style);
