# 2. Formulas and Functions

## Formula rules

- Start formulas with `=`.
- Separate function arguments with commas.
- Use absolute references (`$A$1`) to lock a row and/or column.
- Prefer structured references with tables: `SalesTable[Amount]`.
- Wrap lookup formulas with `IFERROR` only after verifying the expected missing-value behavior.

## Essential formulas

### Arithmetic

```excel
=A2+B2
=A2*B2
=SUM(A2:A100)
=AVERAGE(A2:A100)
=COUNT(A2:A100)
=COUNTA(A2:A100)
```

### Logic

```excel
=IF(A2>=50000,"High","Standard")
=IFS(A2>=80000,"A",A2>=60000,"B",TRUE,"C")
=AND(A2>0,B2="Active")
=OR(A2="Pending",A2="Hold")
```

### Text

```excel
=TRIM(A2)
=UPPER(A2)
=LOWER(A2)
=PROPER(A2)
=LEFT(A2,3)
=RIGHT(A2,4)
=MID(A2,5,6)
=TEXTBEFORE(A2,"-")
=TEXTAFTER(A2,"-")
=TEXTSPLIT(A2,"-")
=TEXTJOIN(" ",TRUE,A2:C2)
```

### Lookups

```excel
=XLOOKUP(A2,EmployeeTable[ID],EmployeeTable[Department],"Not found")
=VLOOKUP(A2,$A:$D,4,FALSE)
=INDEX($C$2:$C$100,MATCH(A2,$A$2:$A$100,0))
```

Prefer `XLOOKUP` for new work. Use exact matching unless a range lookup is explicitly required.

### Conditional calculations

```excel
=SUMIF(CategoryRange,"East",AmountRange)
=SUMIFS(AmountRange,RegionRange,"East",StatusRange,"Paid")
=COUNTIFS(RegionRange,"East",StatusRange,"Open")
=AVERAGEIFS(AmountRange,RegionRange,"West")
```

### Dynamic arrays

```excel
=SORT(A2:D100)
=UNIQUE(A2:A100)
=FILTER(A2:D100,D2:D100="Open","No records")
=SORTBY(A2:D100,C2:C100,-1)
```

## Formula audit checklist

- Verify the formula in one known sample row.
- Check references after adding or removing rows.
- Confirm whether ranges include headers.
- Test blanks and zero values.
- Test duplicate IDs.
- Test unmatched lookup values.
- Compare totals against the source.
