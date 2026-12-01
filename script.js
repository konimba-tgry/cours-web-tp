function valider(){
  let nomsaisi,mail;
  let valide= true ;
  nomsaisi=document.getElementById('nom').value;
  mail=document.getElementById('mail').value;
  if(nomsaisi==="ks"){
    alert("vous avez oublié le champ nom");
  valide = false;

} 
return valide;
}