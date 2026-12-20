// Stand-in for @oai/artifact-tool used by `node src/build.mjs --formulas-only`.
// It accepts every workbook call and keeps nothing: build.mjs records formulas itself.
function inert(name){
  return new Proxy(function(){},{
    get(_,key){
      if(key==='then')return undefined;           // not a promise
      if(key==='name')return name;                // worksheet name used as formulas.json key
      if(key==='length')return 0;
      if(key===Symbol.toPrimitive)return ()=>'';
      if(key==='worksheets')return inert('worksheets');
      if(key==='add'&&name==='worksheets')return sheetName=>inert(sheetName);
      if(key==='values'||key==='formulas')return [[null]];
      return inert(name);
    },
    set(){return true;},
    apply(){return inert(name);},
  });
}
export const Workbook={create:()=>inert('workbook')};
export const SpreadsheetFile={exportXlsx:async()=>({save:async()=>{}})};
