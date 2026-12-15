// // // let ism="Bobur";
// // // let yosh=22;
// // // console.log("Mening ismim:",ism,"yoshim:",yosh,"da");

// // // var z=45;
// // // console.log(z);
// // // console.log(typeof ism);

// // // let yosh =22;
// // // let matnYosh=String(yosh);
// // // console.log(typeof matnYosh);
// // // let matnYosh2=yosh.toString();
// // // console.log(typeof matnYosh2);
// // // let holat=true;
// // // console.log(typeof holat);
// // let narx="25000";
// // let sonNarx2=Number(narx);
// // console.log(typeof narx);
// // console.log(typeof sonNarx,typeof sonNarx2);
// // let Balandlik="175.5px";
// // console.log(parseInt(Balandlik));
// // console.log(parseFloat(Balandlik));
// // console.log(Number(true));
// // console.log(Number(false));
// // console.log(Number("123salom"));
// // console.log(Boolean(1));
// // console.log(Boolean(0));
// // console.log(Boolean(""));
// // console.log(Boolean("Shukurov"));
// // console.log(Boolean("yangi",null));
// // console.log(Boolean(NaN));
// // console.log(Boolean(12121311));
// // console.log(Boolean(-1222231));
// // console.log(Boolean(-0));
// // console.log(Boolean(true));
// // console.log(Boolean(false));
// // console.log(Boolean("true"));
// // console.log(Boolean("false"));

// let a="45";
// let b="25";
// console.log(typeof (a+b));//typeof bn biz har qanday ma'lumotni qaysi turga tegishli ekanligini bilib olamiz
// console.log(typeof(Number(a)+Number(b)));
// let kod=4434324324343;
// console.log(typeof kod,String(kod));
// let uzunlik=kod.toString();
// console.log(uzunlik.length);
// let matn =("lorem ipsum dolor sit amet consectetur adipisicing elit. Quisquam, quod.");
// console.log(matn.length);
// let matn2 = (" Salom  Dunyo");
// console.log(matn2.length);
// let boshliqsiz=matn.replaceAll(" ","");//.replaceAll(" ","") bu bizga matnni stringni orasidagi barcha bo'sh joylarni olib tashlab beradi va biz faqatgina tinish belgilari va matn uzunligini topishimiz mumkin bo'ladi
// console.log(matn2.trim().length);//.length yodda saqlang ! Bu funksiya stringni uzunligini olchash uchun qollaniladi
// console.log(boshliqsiz);
// console.log(boshliqsiz.length);


// console.log(2**16);
// let a=Number(prompt("sonni kiriting \nmen darajasini hisoblayman"));
// let b=Number(prompt("darajasini kiritng:"));
// console.log(a**b);
// alert(a**b);
// console.log(ism); // undefined (xato bermaydi!)
// var ism = "Bobur";
// console.log(ism); // "Bobur"
// var ism;          // E'lon tepaga ko'tarildi
// console.log(ism); // undefined
// ism = "Bobur";    // Qiymat o'z joyida qoldi
// prompt(salomBer()); // "Assalomu alaykum!" (ishlaydi)

// function salomBer() {
//   console.log(("Assalomu alaykum!"));
// }
// let ism="bobur";
// console.log(ism)
// console.log(ism.toUpperCase());
// console.log(ism.toLowerCase());
// console.log(ism.());
// let email="shukurovb926@gmail.com";
// console.log(email);
// let result = email.indexOf("@");
// console.log(result);
// let result2 = email.lastIndexOf("u");
// let result3= email.slice(1,5);// slice esa bizga 1 dan boshlab 5 - orindagi elementgacha olib beradi
// console.log(result2);
// console.log(result3);
// let result4=email.substr(1);// bu metod bizga 1 dan keyin 5 ta belgini olishga yordam beradi
// console.log(result4);
// let result5=email.replace("shukurovb926","shukurov");
// console.log(result5);
// let result6=email.charAt(10);
// console.log(result6);
// const post="lorem ipsum dolor sit amet consectetur adipisicing elit. Quisquam, quod.";
// console.log(post.split('  '));

// console.log(`Bu post ${post} BUUUu ${post}`);
// "use strict"
// let a = 28==34;
// if(a=true) {
//     console.log("Noto'g'ri");
// }
// let age=26;
// console.log(ag===26);
// console.log(age!==26)  
let ism = prompt("Ismingizni kiriting:");
alert(ism)