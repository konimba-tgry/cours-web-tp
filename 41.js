
var verifier=function(){
  if((TP41).forms[0].elements["PC"].value!="admin" && (TP41).forms[0].elements  ["mp"].value!="password"){
    alert("echec de la connexion")
    return false
       }
  
  else 
    print("connexion reussie")
   return true
  }
