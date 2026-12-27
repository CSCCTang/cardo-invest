import { PanelServer } from "./server.js"
const p = new PanelServer({ pkgName: "cardo-invest", label: "t" })
await p.start()
const tok = p.issue().split("#")[1]
console.log("BASE=" + p.origin())
console.log("TOK=" + tok)
await new Promise(r => setTimeout(r, 120000))
