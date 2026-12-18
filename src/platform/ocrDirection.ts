export function directionScore(tsv:string) {
  let total=0, reliable=0, words=0;
  for (const row of tsv.split('\n')) {
    const fields=row.split('\t');
    if (fields[0]!=='5') continue;
    const count=fields[11]?.match(/[a-zA-Z가-힣0-9]/g)?.length ?? 0;
    total+=count;
    const confidence=Number(fields[10]);
    if (count && confidence>=75 && confidence<=100) {
      reliable+=count*confidence/100;
      words++;
    }
  }
  return words>=3 && reliable>=total*0.55 ? reliable : 0;
}

