/* Ever Freeze INR conversion. Calculations run locally in Excel. */
function below20(n){return ["Zero","One","Two","Three","Four","Five","Six","Seven","Eight","Nine","Ten","Eleven","Twelve","Thirteen","Fourteen","Fifteen","Sixteen","Seventeen","Eighteen","Nineteen"][n];}
function below100(n){if(n<20)return below20(n);const t=["","","Twenty","Thirty","Forty","Fifty","Sixty","Seventy","Eighty","Ninety"];return t[Math.floor(n/10)]+(n%10?"-"+below20(n%10):"");}
function below1000(n){if(n<100)return below100(n);const h=below20(Math.floor(n/100))+" Hundred";return h+(n%100?" "+below100(n%100):"");}
function indianWords(n){if(n===0)return "Zero";const a=[];const c=Math.floor(n/10000000),l=Math.floor(n/100000)%100,t=Math.floor(n/1000)%100,r=n%1000;if(c)a.push(below1000(c)+" Crore");if(l)a.push(below100(l)+" Lakh");if(t)a.push(below100(t)+" Thousand");if(r)a.push(below1000(r));return a.join(" ");}
function amountInWords(amount){
 if(typeof amount!=="number"||!Number.isFinite(amount))return "Please provide a numeric amount";
 const paiseTotal=Math.round(Math.abs(amount)*100+1e-8);
 if(!Number.isSafeInteger(paiseTotal)||paiseTotal>999999999999)return "Amount exceeds supported limit";
 const rupees=Math.floor(paiseTotal/100),paise=paiseTotal%100;
 let out="INR "+indianWords(rupees)+(rupees===1?" Rupee":" Rupees");
 if(paise)out+=" and "+below100(paise)+(paise===1?" Paisa":" Paise");
 if(amount<0)out=out.replace(/^INR /,"INR Minus ");
 return out+" Only";
}
/**
 * Converts a numeric amount into Indian Rupees and Paise in words.
 * @customfunction
 * @param {number} amount Amount in INR. Use a cell reference such as K35.
 * @returns {string} Amount beginning with INR and ending in Only.
 */
function AMOUNTINWORDS(amount){return amountInWords(amount);}
CustomFunctions.associate("AMOUNTINWORDS",amountInWords);