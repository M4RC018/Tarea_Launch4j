
package group.buscaminas;
import java.util.Scanner;
public class NewMain {


    public static void main(String[] args) {
        int m = 6;
        boolean b = true;
        int [] lista = new int[m];
        for (int i = 0; i < lista.length; i++){
            lista[i] = i % 2; 
            if(i%2 == 0){
                for(int j = 0; j < lista.length; j++){
                    System.out.print(lista[j] + " ");
                }
                b = !b;
            }else{
               for(int k = lista.length - 1; k >= 0; --k){
                   System.out.print(lista[k] + " ");
               }
            }
            b = !b;
            
        }   
        System.out.println();
    }
    
}
