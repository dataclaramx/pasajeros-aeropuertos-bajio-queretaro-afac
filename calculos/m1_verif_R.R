# M1 Aeropuerto - verificacion con R (programa independiente de Python)
# Lee la cache de la tabla dinamica del Excel de la AFAC (sin modificarlo) y recalcula las cifras de la nota.
suppressMessages(library(xml2))
args <- commandArgs(TRUE); xl <- args[1]
td <- tempfile(); unzip(xl, files=c("xl/pivotCache/pivotCacheDefinition1.xml","xl/pivotCache/pivotCacheRecords1.xml"), exdir=td)
d <- read_xml(file.path(td,"xl/pivotCache/pivotCacheDefinition1.xml")); xml_ns_strip(d)
cf <- xml_find_all(d, "//cacheFields/cacheField")
nombres <- xml_attr(cf, "name")
comp <- lapply(cf, function(f) xml_attr(xml_children(xml_find_first(f,"sharedItems")), "v"))
r <- read_xml(file.path(td,"xl/pivotCache/pivotCacheRecords1.xml")); xml_ns_strip(r)
recs <- xml_children(r)
filas <- lapply(recs, function(e){ ch <- xml_children(e); tg <- xml_name(ch); v <- xml_attr(ch,"v")
  out <- vector("list", length(ch))
  for(i in seq_along(ch)){ out[[i]] <- if(tg[i]=="x") comp[[i]][as.integer(v[i])+1] else if(tg[i]=="n") as.numeric(v[i]) else if(tg[i]=="m") NA else v[i] }
  out })
meses <- c("ENE","FEB","MAR","ABR","MAY","JUN","JUL","AGO","SEP","OCT","NOV","DIC")
im <- which(sub("/.*","",nombres) %in% meses)
iop <- which(nombres=="OPCIONES/ OPTIONS"); iti <- which(nombres=="TIPO/ TYPE"); ian <- grep("YEAR", nombres); iae <- which(nombres=="AEROPUERTO / AIRPORT")
rows <- list()
for(f in filas){ if(!startsWith(as.character(f[[iop]]),"PASAJEROS")) next
  for(k in seq_along(im)){ v <- f[[im[k]]]; if(is.numeric(v) && !is.na(v)) rows[[length(rows)+1]] <- data.frame(a=f[[iae]], y=as.integer(f[[ian]]), m=k, t=ifelse(startsWith(f[[iti]],"NACIONAL"),"NAC","INT"), v=v) } }
D <- do.call(rbind, rows)
S <- function(a=NULL,y,ms=1:10,t=c("NAC","INT")){ x <- D[D$y==y & D$m %in% ms & D$t %in% t,]; if(!is.null(a)) x <- x[x$a==a,]; sum(x$v) }
pc <- function(n,o) sprintf("%.1f", (n/o-1)*100)
B <- "BAJIO"; Q <- "QUER\u00c9TARO"
cat("Aeropuertos en el archivo:", length(unique(D$a)), "\n")
cat("Ene-oct 2025 vs 2026\n")
for(a in list(B,Q,NULL)){ n <- if(is.null(a)) "PAIS" else a; cat(n, S(a,y=2025), S(a,y=2026), pc(S(a,y=2026),S(a,y=2025)), "\n") }
cat("Mes por mes (total) 2026 vs 2025\n")
for(a in c(B,Q)) cat(a, sapply(1:10, function(m) pc(S(a,2026,m),S(a,2025,m))), "\n")
cat("Nac/Int ene-oct\n")
for(a in list(B,Q,NULL)) for(t in c("NAC","INT")){ n <- if(is.null(a)) "PAIS" else a; cat(n,t,S(a,2025,t=t),S(a,2026,t=t),pc(S(a,2026,t=t),S(a,2025,t=t)),"\n") }
cat("Internacionales por mes Q vs B (meses donde Q>B, toda la serie)\n")
for(y in 2006:2026) for(m in 1:12){ q <- S(Q,y,m,"INT"); b <- S(B,y,m,"INT"); if(q>b && b>0) cat(y,m,q,b,"\n") }
cat("Total por mes 2026: meses donde Q>=B:", sum(sapply(1:10,function(m) S(Q,2026,m)>=S(B,2026,m))), "\n")
cat("Veces B/Q ene-oct: 2006", sprintf("%.1f",S(B,2006)/S(Q,2006)), "2019", sprintf("%.1f",S(B,2019)/S(Q,2019)), "2026", sprintf("%.1f",S(B,2026)/S(Q,2026)), "\n")
cat("2026 vs 2019: B", pc(S(B,2026),S(B,2019)), "Q", pc(S(Q,2026),S(Q,2019)), "PAIS", pc(S(NULL,2026),S(NULL,2019)), "\n")
tb <- sapply(2006:2026, function(y) S(B,y)); cat("Anio con mas pasajeros Bajio (ene-oct):", (2006:2026)[which.max(tb)], max(tb), "\n")
cat("Serie ene-oct (anio, Bajio, Queretaro)\n"); for(y in 2006:2026) cat(y, S(B,y), S(Q,y), "\n")
cat("INT 2026 por mes (mes, Bajio, Queretaro)\n"); for(m in 1:10) cat(m, S(B,2026,m,"INT"), S(Q,2026,m,"INT"), "\n")
