select /*+ PARALLEL(4) */
 lp.toboid as "Код ТОБО",
 lp.tobo_sname as "Наименование минибанка",
 lp.TOBOGROUPSNAME AS "Смартбанк",
 lp.dealid as "Код сделки",
 lp.siteid as "МФО",
 substr(lp.currprincipalaccountno, 1, 5) as "Сокр. БС",
 lp.contragentid as "Код контрагента",
 lp.currencyid as "Валюта коди",
 ROUND(LP.CURRENTINTERESTRATE, 2) AS "Текущая проц.ставка",
 lp.DEALDATE as "Дата договора",
 lp.EXPECTEDCLOSEDATE as "Дата окончание договора",
 lp.FIRSTGIVENDATE as "Дата выдачи кредита",
 lp.DEALNO as "Номер кредитного договора",
 ltp.LOANTYPENAME as "Описание типа кредита",
 lntp.DESCRIPTION as "Описание типа коммерческого кредита",
 lp.contragentname as "Наименование клиента",
 pnfl.PINFL as "ПИНФЛ",
 lp.clientpassportno as "Серия и Номер паспорта",
 
 -- 🔴 ТЎҒИРЛАНДИ #2: Эквивалент курс бўйича ҳисобланди
 lp.amount / 100 as "Сумма кредита (Номинал)",
 lp.amount / 100 * r.rate / r.base as "Сумма кредита (Эквивалент)",
 
 -- Остаток ОД / NPL
 ((case
   when lp.principalaccountno = lp.rolloveraccountno OR
        lp.principalaccountno IS NULL then
    0
   else
    nvl(lp.principalamounteq, 0)
 end) + lp.OVERDUEAMOUNTEQ + lp.CLAIMPRINCIPALAMOUNTEQ +
 ABS(lp.REVISEDPRINCIPALAMOUNTEQ) + ABS(lp.REVISEDROLLOVERAMOUNTEQ) +
 lp.CLAIMOVERDUEAMOUNTEQ + case
   when lp.Revisedrolloveraccno = lp.rolloveraccountno OR
        lp.rolloveraccountno IS NULL then
    0
   else
    lp.ROLLOVERAMOUNTEQ
 end) / 100 as "Остаток ОД / NPL",
 
 lp.overdueamounteq / 100 as "Из них просроченные ОД",
 lp.CLAIMPRINCIPALAMOUNTEQ / 100 as "Из них Судебные ОД",
 (ABS(lp.REVISEDPRINCIPALAMOUNTEQ) + ABS(lp.REVISEDROLLOVERAMOUNTEQ)) / 100 as "Из них пересмотренные кредиты",
 lp.CLAIMOVERDUEAMOUNTEQ / 100 as "Просроченые Судебные ОД",
 
 -- Всего просроченные ОД без списанных
 (lp.overdueamounteq + lp.CLAIMOVERDUEAMOUNTEQ) / 100 as "Всего просроченные ОД без списанных",
 
 lp.intaccrualamount * r.rate / r.base / 100 as "Начисленные проценты",
 (lp.intoverdueamounteq + lp.intoverdue31amounteq) / 100 as "Просроченные проценты",
 nvl(lp.feeaccrual_16405_amounteq, 0) / 100 as "Остаток на счете начисленной пени 16405",
 nvl(lp.feeoverdue_16405_amounteq, 0) / 100 as "Сальдо проср. пени экв - 16405",
 
 -- Общая просроченная задолженность (экв.)
 (lp.overdueamounteq + lp.CLAIMOVERDUEAMOUNTEQ + lp.intoverdueamounteq +
 lp.intoverdue31amounteq + nvl(lp.feeaccrual_16405_amounteq, 0) +
 nvl(lp.feeoverdue_16405_amounteq, 0)) / 100 as "Общая просроченная задолженность (экв.)",
 
 -- 🔴 ТЎҒИРЛАНДИ #1: feeoverdue_16405 қўшилди
 -- Общая задолженность
 (((case
   when lp.principalaccountno = lp.rolloveraccountno OR
        lp.principalaccountno IS NULL then
    0
   else
    nvl(lp.principalamounteq, 0)
 end) + lp.OVERDUEAMOUNTEQ + lp.CLAIMPRINCIPALAMOUNTEQ +
 ABS(lp.REVISEDPRINCIPALAMOUNTEQ) + ABS(lp.REVISEDROLLOVERAMOUNTEQ) +
 lp.CLAIMOVERDUEAMOUNTEQ + case
   when lp.Revisedrolloveraccno = lp.rolloveraccountno OR
        lp.rolloveraccountno IS NULL then
    0
   else
    lp.ROLLOVERAMOUNTEQ
 end) + (lp.intaccrualamount * r.rate / r.base) + lp.intoverdueamounteq +
 lp.intoverdue31amounteq + nvl(lp.feeaccrual_16405_amounteq, 0) +
 nvl(lp.feeoverdue_16405_amounteq, 0) -- ← ҚЎШИЛДИ
 ) / 100 as "Общая задолженность",
 
 -- Списанные / Безнадежные
 (lp.HOPELESSAMOUNTEQ + lp.HOPELESSOVERDUEAMOUNTEQ) / 100 as "Остаток 95413 (общий) экв.",
 (nvl(lp.inthopelessamounteq, 0) + nvl(lp.feedoubtob_91501_amounteq, 0) +
 nvl(lp.feeoutbalance_91501_amounteq, 0) +
 nvl(lp.Claimintaccrualamounteq, 0) + nvl(lp.Claimintoverdueamounteq, 0)) / 100 as "Остаток 91501 (общий) экв.",
 (nvl(lp.feedoubtob_91505_amounteq, 0) +
 nvl(lp.feeoutbalance_91505_amounteq, 0)) / 100 as "Остаток 91505 (общий) экв.",
 (nvl(lp.feedoubtob_95497_amounteq, 0) +
 nvl(lp.feeoutbalance_95497_amounteq, 0)) / 100 as "Остаток 95497 (общий) экв.",
 
 -- Остаток ОД / NPL с учётом безнадёжной (+95413)
 (((case
   when lp.principalaccountno = lp.rolloveraccountno OR
        lp.principalaccountno IS NULL then
    0
   else
    nvl(lp.principalamounteq, 0)
 end) + lp.OVERDUEAMOUNTEQ + lp.CLAIMPRINCIPALAMOUNTEQ +
 ABS(lp.REVISEDPRINCIPALAMOUNTEQ) + ABS(lp.REVISEDROLLOVERAMOUNTEQ) +
 lp.CLAIMOVERDUEAMOUNTEQ + case
   when lp.Revisedrolloveraccno = lp.rolloveraccountno OR
        lp.rolloveraccountno IS NULL then
    0
   else
    lp.ROLLOVERAMOUNTEQ
 end) + lp.HOPELESSAMOUNTEQ + lp.HOPELESSOVERDUEAMOUNTEQ) / 100 as "Остаток ОД / NPL с учётом безнадёжной",
 
 -- 🔴 ТЎҒИРЛАНДИ #1: feeoverdue_16405 қўшилди
 -- Общая просроченная задолженность (экв.) + 95413 + 91501
 (lp.overdueamounteq + lp.CLAIMOVERDUEAMOUNTEQ + lp.intoverdueamounteq +
 lp.intoverdue31amounteq + nvl(lp.feeaccrual_16405_amounteq, 0) +
 nvl(lp.feeoverdue_16405_amounteq, 0) -- ← ҚЎШИЛДИ
 + lp.HOPELESSAMOUNTEQ + lp.HOPELESSOVERDUEAMOUNTEQ +
 nvl(lp.inthopelessamounteq, 0) + nvl(lp.feedoubtob_91501_amounteq, 0) +
 nvl(lp.feeoutbalance_91501_amounteq, 0)) / 100 as "Общая просроченная задолженность (экв.) + 95413 + 91501",
 
 -- 🔴 ТЎҒИРЛАНДИ #1: feeoverdue_16405 қўшилди
 -- Общая задолженность + 95413 + 91501 + 91505
 (((case
   when lp.principalaccountno = lp.rolloveraccountno OR
        lp.principalaccountno IS NULL then
    0
   else
    nvl(lp.principalamounteq, 0)
 end) + lp.OVERDUEAMOUNTEQ + lp.CLAIMPRINCIPALAMOUNTEQ +
 ABS(lp.REVISEDPRINCIPALAMOUNTEQ) + ABS(lp.REVISEDROLLOVERAMOUNTEQ) +
 lp.CLAIMOVERDUEAMOUNTEQ + case
   when lp.Revisedrolloveraccno = lp.rolloveraccountno OR
        lp.rolloveraccountno IS NULL then
    0
   else
    lp.ROLLOVERAMOUNTEQ
 end) + (lp.intaccrualamount * r.rate / r.base) + lp.intoverdueamounteq +
 lp.intoverdue31amounteq + nvl(lp.feeaccrual_16405_amounteq, 0) +
 nvl(lp.feeoverdue_16405_amounteq, 0) -- ← ҚЎШИЛДИ
 + lp.HOPELESSAMOUNTEQ + lp.HOPELESSOVERDUEAMOUNTEQ +
 nvl(lp.inthopelessamounteq, 0) + nvl(lp.feedoubtob_91501_amounteq, 0) +
 nvl(lp.feeoutbalance_91501_amounteq, 0) +
 nvl(lp.feedoubtob_91505_amounteq, 0) +
 nvl(lp.feeoutbalance_91505_amounteq, 0)) / 100 as "Общая задолженность + 95413 + 91501+91505",
 
 -- Таъминот
 dsd.transport_amount as "Транспортное средства",
 
 -- Резервлар
 (lp.reserveamounteq + lp.oldreserveamounteq) / 100 as "Остаток резерва по ОД (эквивалент)",
 lp.interestreservamounteq / 100 as "Остаток резерва по процентам (эквивалент) 16399",
 lp.feeerestreservamounteq / 100 as "Остаток резерва по пению (эквивалент) 16499",
 ((lp.reserveamounteq + lp.oldreserveamounteq) + lp.interestreservamounteq +
 lp.feeerestreservamounteq) / 100 as "Итого резервы",
 
 -- Ставка резерва
 case
   when nvl(ql.ID, 1) = 1 then
    0
   when ql.ID = 2 then
    10
   when ql.ID = 3 then
    25
   when ql.ID = 4 then
    50
   when ql.ID = 5 then
    100
   else
    0
 end as "%% Ставка резерва",
 
 case
   when nvl(ql.ID, 0) = 0 then
    1
   else
    ql.ID
 end as "Код категория качества",
 rq.id as "Код заявки",
 coalesce(lp.rolloveraccountno, lp.principalaccountno) as "Счет основной задолженности",
 nvl(lp.Revisedrolloveraccno, lp.Revisedprincipalaccno) as "Счет пересмотренной задолженности",
 lp.OVERDUEACCOUNTNO as "Счет просроченной задолженности",
 lp.INTERESTOVERDUEACCOUNTNO as "16377",
 lp.INTERESTOVERDUE31ACCOUNTNO as "16377-2",
 lp.CLAIMPRINCIPALACCNO as "15703-001",
 lp.CLAIMOVERDUEACCNO as "15703-002",
 lp.FEEACCRUALACCOUNTNO_16405 as "16405-01",
 lp.FEEOVERDUEACCOUNTNO_16405 as "16405-02",
 lp.HOPELESSACCOUNTNO as "95413-01",
 lp.HOPELESSOVERDUEACCNO as "95413-02",
 
 lp.overdue_days_max as "Макс.факт.кол-во дней просрочки",
 case
   when nvl(lp.overdue_days_max, 0) = 0 then
    '0 дней'
   when lp.overdue_days_max > 0 and lp.overdue_days_max <= 30 then
    'до 30'
   when lp.overdue_days_max > 30 and lp.overdue_days_max <= 60 then
    '30+'
   when lp.overdue_days_max > 60 and lp.overdue_days_max <= 90 then
    '61-90'
   when lp.overdue_days_max > 90 and lp.overdue_days_max <= 120 then
    '90+'
   when lp.overdue_days_max > 120 and lp.overdue_days_max <= 180 then
    '120+'
   when lp.overdue_days_max > 180 and lp.overdue_days_max <= 365 then
    '180+'
   when lp.overdue_days_max > 365 then
    '365+'
   else
    '0 дней'
 end as "Корзина",
 adr."Юридический адрес- Область",
 adr."Фактический адрес- Область",
 adr."Код района (Юридический)",
 adr."Фактический адрес- Район"

  from creator_k.Loan_Portfolio_Best lp
  left join creator_k.currencyrateall r
    on r.arcdate = lp.arcdate
   and r.currencyid = lp.currencyid

-- 🔴 ТЎҒИРЛАНДИ #3: Дублирование олди олинди
  left join creator_k.loanrequestuz rq
    on rq.id = (select max(rq2.id)
                  from creator_k.loanrequestuz rq2
                 where rq2.dealid = lp.dealid)

  left join b2_olap_uz.DIMDBT_QUALITYCLASS ql
    on lp.QUALITYCLASSID = ql.ID
  left join creator_k.commercialloantype lntp
    on lp.COMMERCIALLOANTYPEID = lntp.ID
  left join creator_k.loantype ltp
    on ltp.loantypecode = rq.loantype

-- Манзиллар қисми
  left join (select cal.contragentid,
                    cal.siteid,
                    max(case
                          when cal.addresstypeid = 1 then
                           ad.region
                        end) as "Юридический адрес- Область",
                    max(case
                          when cal.addresstypeid = 0 then
                           ad.region
                        end) as "Фактический адрес- Область",
                    max(case
                          when cal.addresstypeid = 1 then
                           ad.regiondistrict
                        end) as "Код района (Юридический)",
                    max(case
                          when cal.addresstypeid = 0 then
                           ad.regiondistrict
                        end) as "Фактический адрес- Район"
               from creator_k.contragentaddress_link cal
               join creator_k.address2_new ad
                 on cal.addressid = ad.id
              where cal.addresstypeid in (1, 0)
              group by cal.contragentid, cal.siteid) adr
    on (lp.contragentid = adr.contragentid and adr.siteid = lp.siteid)

-- ПИНФЛ
  left join (select siteid, contragentid, valuetext as PINFL
               from (select h.siteid,
                            h.contragentid,
                            h.valuetext,
                            row_number() over (partition by h.contragentid, h.siteid order by h.validfrom desc) as rn
                       from creator_k.contragentagileparam_history h
                      where h.agileparamid = '151188'
                        and h.validtill = date '3500-01-01')
              where rn = 1) pnfl
    on pnfl.contragentid = lp.contragentid
   and pnfl.siteid = lp.siteid

-- Гаров таъминоти (Транспорт)
  left join (select coalesce(lk2.dealid2, lk.dealid1) as loandealid,
                    max(case
                          when dim.creditnbusupplyid in (23) then
                           dsd.accountedamount / r.base * r.rate / 100
                          else
                           null
                        end) as transport_amount
               from creator_k.dealsecurity dsd
               left join creator_k.deal dl
                 on dl.id = dsd.dealid
                and dl.siteid = dsd.siteid
               left join creator_k.deallink lk
                 on lk.dealid2 = dsd.dealid
                and lk.linktypeid = 35004
                and &report_date between lk.fromdate and lk.tilldate
               left join creator_k.creditsupply dim
                 on dim.id = dsd.creditsupplyid
               left join creator_k.currencyrateall r
                 on r.arcdate = &report_date
                and r.currencyid = dsd.currencyid
               left join creator_k.deallink lk2
                 on lk2.dealid1 = lk.dealid2
                and lk2.linktypeid = 35103
                and &report_date between lk2.fromdate and lk2.tilldate
              where nvl(dl.closedate, &report_date) >= &report_date
              group by coalesce(lk2.dealid2, lk.dealid1)) dsd
    on dsd.loandealid = lp.dealid

 where lp.arcdate = &report_date
   and lp.dealtypeid in (&dezaltype)
