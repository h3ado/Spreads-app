/**
 * Bank and accounting export fixtures, made up for the tests (no real people, accounts or
 * merchants' data): the header layouts of each preset with a few transactions.
 */

export const CHASE_CHECKING = `Details,Posting Date,Description,Amount,Type,Balance,Check or Slip #,
DEBIT,01/16/2024,"WHOLE FOODS MKT #123",-54.21,DEBIT_CARD,1945.79,,
CREDIT,01/15/2024,"ACME PAYROLL PPD ID: 999",2000.00,ACH_CREDIT,2000.00,,
DEBIT,01/02/2024,"CHECK 1001",-100.00,CHECK_PAID,0.00,1001,
`

export const CHASE_CARD = `Transaction Date,Post Date,Description,Category,Type,Amount,Memo
01/20/2024,01/21/2024,STARBUCKS STORE 1,Food & Drink,Sale,-5.75,
01/18/2024,01/19/2024,AMAZON MKTPL,Shopping,Sale,-23.10,
01/10/2024,01/10/2024,Payment Thank You-Mobile,,Payment,500.00,
`

export const BOA_CHECKING = `Description,,Summary Amt.
Beginning balance as of 01/01/2024,,"1,000.00"
Total credits,,"1,500.00"
Total debits,,"-200.00"
Ending balance as of 01/31/2024,,"2,300.00"

Date,Description,Amount,Running Bal.
01/01/2024,Beginning balance as of 01/01/2024,,"1,000.00"
01/05/2024,"PAYROLL ACME DES:PAYROLL","1,500.00","2,500.00"
01/21/2024,"CITY WATER UTIL","-200.00","2,300.00"
`

export const BOA_CARD = `Posted Date,Reference Number,Payee,Address,Amount
01/12/2024,24692164012345678901234,"SHELL OIL 5744","HOUSTON TX ",-40.00
01/14/2024,24692164012345678901235,"PAYMENT - THANK YOU","",250.00
`

export const WELLS_FARGO = `"01/22/2024","-12.50","*","","PURCHASE AUTHORIZED ON 01/20 CORNER CAFE"
"01/19/2024","1200.00","*","","ONLINE TRANSFER FROM SAVINGS"
"01/17/2024","-80.00","*","1042","CHECK # 1042"
`

export const BARCLAYS = `Number,Date,Account,Amount,Subcategory,Memo
,15/01/2024,20-00-00 12345678,-12.99,Debit,SPOTIFY UK             ON 14 JAN          BCC
,16/01/2024,20-00-00 12345678,1500.00,Credit,EMPLOYER LTD SALARY
,20/01/2024,20-00-00 12345678,-35.00,Direct Debit,MOBILE PHONE CO
`

export const HSBC_UK = `15/01/2024,SAINSBURYS S/MKTS,-32.40
18/01/2024,SALARY EMPLOYER LTD,"2,100.00"
25/01/2024,TFL TRAVEL CH,-7.80
`

export const LLOYDS = `Transaction Date,Transaction Type,Sort Code,Account Number,Transaction Description,Debit Amount,Credit Amount,Balance
02/01/2024,DEB,'30-00-00,12345678,GREGGS 1234,3.50,,996.50
05/01/2024,BGC,'30-00-00,12345678,EMPLOYER LTD,,2000.00,2996.50
20/01/2024,DD,'30-00-00,12345678,COUNCIL TAX,120.00,,2876.50
`

export const MONZO = `Transaction ID,Date,Time,Type,Name,Emoji,Category,Amount,Currency,Local amount,Local currency,Notes and #tags,Address,Receipt,Description,Category split,Money Out,Money In
tx_0001,03/01/2024,08:15:00,Card payment,Pret A Manger,,Eating out,-4.25,GBP,-4.25,GBP,,1 High St,,PRET A MANGER LONDON,,-4.25,
tx_0002,04/01/2024,12:00:00,Faster payment,Employer Ltd,,Income,1800.00,GBP,1800.00,GBP,January,,,EMPLOYER LTD,,,1800.00
tx_0003,31/01/2024,19:30:00,Card payment,Cinema City,,Entertainment,-12.00,GBP,-12.00,GBP,,,,CINEMA CITY,,-12.00,
`

export const STARLING = `Date,Counter Party,Reference,Type,Amount (GBP),Balance (GBP),Spending Category,Notes
01/01/2024,Opening Balance,,,0.00,500.00,,
13/01/2024,Corner Shop,CORNER SHOP,CONTACTLESS,-2.10,497.90,GROCERIES,
14/01/2024,Employer Ltd,SALARY JAN,FASTER PAYMENT,1500.00,1997.90,INCOME,
`

export const REVOLUT = `Type,Product,Started Date,Completed Date,Description,Amount,Fee,Currency,State,Balance
CARD_PAYMENT,Current,2024-01-05 10:23:11,2024-01-06 09:00:00,Bakery,-6.40,0.00,EUR,COMPLETED,193.60
TOPUP,Current,2024-01-02 08:00:00,2024-01-02 08:00:05,Top-Up by *1234,200.00,0.00,EUR,COMPLETED,200.00
`

export const WISE = `TransferWise ID,Date,Amount,Currency,Description,Payment Reference,Running Balance,Exchange From,Exchange To,Exchange Rate,Payer Name,Payee Name,Payee Account Number,Merchant,Card Last Four Digits,Card Holder Full Name,Attachment,Note,Total fees
TRANSFER-1001,15-01-2024,-250.00,EUR,Sent money to A Person,rent,750.00,,,,,A Person,,,,,,,1.20
CARD-2002,20-01-2024,-9.50,EUR,Card transaction of 9.50 EUR issued by Book Shop,,740.50,,,,,,,Book Shop,4321,A Holder,,,0.00
`

export const QBO_TRANSACTION_DETAIL = `Example Company Ltd
Transaction Detail
"January 1-31, 2024"

,Date,Transaction Type,Num,Name,Memo/Description,Account,Split,Amount,Balance
Checking,,,,,,,,,
,01/03/2024,Expense,101,Office Supplies Co,Printer paper,Checking,Office Expenses,-45.00,-45.00
,01/09/2024,Deposit,,Client A,Invoice 1001 payment,Checking,Accounts Receivable,"1,200.00","1,155.00"
,01/25/2024,Check,1002,Landlord LLC,January rent,Checking,Rent,(900.00),255.00
Total for Checking,,,,,,,,$255.00,
TOTAL,,,,,,,,$255.00,
`

export const QBO_GENERAL_LEDGER = `Example Company Ltd
General Ledger
"January 2024"

,Date,Transaction Type,Num,Name,Memo/Description,Split,Amount,Balance
Checking,,,,,,,,
,01/03/2024,Expense,101,Office Supplies Co,Printer paper,Office Expenses,-45.00,-45.00
,01/09/2024,Deposit,,Client A,Invoice 1001 payment,Accounts Receivable,1200.00,1155.00
Total for Checking,,,,,,,$1155.00,
`

export const XERO_ACCOUNT_TRANSACTIONS = `Account Transactions
Example Org
For the period 1 January 2024 to 31 January 2024

Date,Source,Description,Reference,Debit (GBP),Credit (GBP),Running Balance (GBP),Gross (GBP),VAT (GBP)
Business Account,,,,,,,,
02 Jan 2024,Spend Money,Stationery shop,EXP-1,,25.00,-25.00,-25.00,-4.17
09 Jan 2024,Receive Money,Client B payment,INV-7,"1,000.00",,975.00,"1,000.00",0.00
Total Business Account,,,,"1,000.00",25.00,,,
`

export const XERO_GENERAL_LEDGER = `General Ledger
Example Org
For the period 1 January 2024 to 31 January 2024

Date,Source,Contact,Description,Reference,Debit,Credit,Running Balance,Gross,Tax
Business Account,,,,,,,,,
03 Jan 2024,Spend Money,Paper Co,Printer paper,EXP-2,,45.00,-45.00,-45.00,0.00
Total Business Account,,,,,0.00,45.00,,,
`

export const GENERIC_DEBIT_CREDIT = `Posting Date,Narrative,Paid out,Paid in,Running Balance
2024-01-02,Card purchase BAKERY,4.50,,95.50
2024-01-03,Transfer in,,100.00,195.50
`

export const OFX_SGML = `OFXHEADER:100
DATA:OFXSGML
VERSION:102
SECURITY:NONE
ENCODING:USASCII
CHARSET:1252
COMPRESSION:NONE
OLDFILEUID:NONE
NEWFILEUID:NONE

<OFX>
<SIGNONMSGSRSV1><SONRS><STATUS><CODE>0<SEVERITY>INFO</STATUS><DTSERVER>20240131120000<LANGUAGE>ENG</SONRS></SIGNONMSGSRSV1>
<BANKMSGSRSV1><STMTTRNRS><TRNUID>1<STATUS><CODE>0<SEVERITY>INFO</STATUS>
<STMTRS><CURDEF>USD
<BANKACCTFROM><BANKID>000000000<ACCTID>EXAMPLE-1234<ACCTTYPE>CHECKING</BANKACCTFROM>
<BANKTRANLIST><DTSTART>20240101<DTEND>20240131
<STMTTRN>
<TRNTYPE>DEBIT
<DTPOSTED>20240105120000[-5:EST]
<TRNAMT>-42.17
<FITID>2024010501
<NAME>GROCERY MART &amp; DELI
<MEMO>POS PURCHASE
</STMTTRN>
<STMTTRN>
<TRNTYPE>CREDIT
<DTPOSTED>20240110
<TRNAMT>1500.00
<FITID>2024011002
<NAME>ACME PAYROLL
</STMTTRN>
<STMTTRN>
<TRNTYPE>CHECK
<DTPOSTED>20240115
<TRNAMT>-200.00
<FITID>2024011503
<CHECKNUM>1043
<NAME>CHECK 1043
</STMTTRN>
</BANKTRANLIST>
<LEDGERBAL><BALAMT>1257.83<DTASOF>20240131</LEDGERBAL>
</STMTRS></STMTTRNRS></BANKMSGSRSV1>
</OFX>
`

export const OFX_XML = `<?xml version="1.0" encoding="UTF-8" standalone="no"?>
<?OFX OFXHEADER="200" VERSION="220" SECURITY="NONE" OLDFILEUID="NONE" NEWFILEUID="NONE"?>
<OFX>
  <CREDITCARDMSGSRSV1><CCSTMTTRNRS><TRNUID>0</TRNUID>
    <CCSTMTRS>
      <CURDEF>GBP</CURDEF>
      <CCACCTFROM><ACCTID>XXXX-9876</ACCTID></CCACCTFROM>
      <BANKTRANLIST>
        <DTSTART>20240101</DTSTART><DTEND>20240131</DTEND>
        <STMTTRN><TRNTYPE>DEBIT</TRNTYPE><DTPOSTED>20240112000000.000[0:GMT]</DTPOSTED><TRNAMT>-19.99</TRNAMT><FITID>CC-1</FITID><PAYEE><NAME>Streaming Service</NAME></PAYEE><MEMO>Monthly &lt;plan&gt;</MEMO></STMTTRN>
        <STMTTRN><TRNTYPE>CREDIT</TRNTYPE><DTPOSTED>20240120</DTPOSTED><TRNAMT>100.00</TRNAMT><FITID>CC-2</FITID><NAME>Payment received</NAME></STMTTRN>
      </BANKTRANLIST>
      <LEDGERBAL><BALAMT>-80.01</BALAMT><DTASOF>20240131</DTASOF></LEDGERBAL>
    </CCSTMTRS>
  </CCSTMTTRNRS></CREDITCARDMSGSRSV1>
</OFX>
`
