public class SumNumbers {
    public static void main(String[ ] args) { 
        int sum=1;
        int i=0;
        for(; sum<=100;sum=sum+1){
            i=sum+i;
         }System.out.println("1 + 2 + 3 + ... + 100 = " + i);
    }
}