Map table headers to combine files with different column headers
```
= Table.TransformColumnNames(DetectIT_Sheet, each
 List.Accumulate(Table.ToRecords(Mapping), _ ,
 (state, current)=> Text.Replace(Text.Upper(state), current[Before], current[After])))
```
