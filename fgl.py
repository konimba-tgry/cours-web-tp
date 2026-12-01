import numpy as np
A=[[1,0],[0,2],[3,2]]

B=[4,12,18]
print("A=",A),
print("B=",B)

def mise_en_forme_std(A,B):
   m = len(A)
   n = len(A[0])
   #zero_matrix=np.zeros((3,3))
   #print(zero_matrix)
   #zero_array= np.zeros(3)
   #print(zero_array)
   #print(np.shape(A))
   #print(np.shape(zero_matrix))
   #I=[[1,0,0],[0,1,0],[0,0,1]] n
   #print("Matrice d'identité")
   #print(I)
   #A_std=[]
   #b_std=B
   #for j,k in zip(A,I):
    #A_std.append (j.extend(k))
    #A_std = j+k
    #return A_std,b_std 
   
#print(mise_en_forme_std(A,B))
   A_std=[]
   B_std=B
   for i in range(m):
        ligne = A[i]+ [0]*m
        ligne[n+i]=1
        A_std.append(ligne)
    
   return A_std,B_std

print(mise_en_forme_std(A,B))

