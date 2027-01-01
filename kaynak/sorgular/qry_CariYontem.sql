SELECT "KASA" AS KT, k.KasaHareketID AS KID, Nz(ks.KasaTuru,"Nakit") AS HesapTuru
FROM tbl_KasaHareket AS k LEFT JOIN tbl_Kasa AS ks ON k.KasaID=ks.KasaID
WHERE k.IptalMi=False AND Nz(k.KaynakTipi,"MANUEL")="MANUEL"
UNION ALL SELECT k.KaynakTipi, k.KaynakID, First(Nz(ks.KasaTuru,"Nakit"))
FROM tbl_KasaHareket AS k LEFT JOIN tbl_Kasa AS ks ON k.KasaID=ks.KasaID
WHERE k.IptalMi=False AND k.KaynakTipi In ("TESLIM","ALIMSATIM") AND k.KaynakID Is Not Null
GROUP BY k.KaynakTipi, k.KaynakID;