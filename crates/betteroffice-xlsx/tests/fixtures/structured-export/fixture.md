<!-- xlsx-export:0 -->
## Data

<!-- xlsx-export:1 -->
<table>
<thead><tr><th></th><th>A</th><th>B</th><th>C</th><th>D</th><th>F</th><th>G</th><th>H</th><th>I</th><th>J</th><th>K</th></tr></thead>
<tbody>
<tr><th>1</th><td>Name</td><td>Qty</td><td>Price</td><td>Total</td><td></td><td></td><td></td><td></td><td></td><td></td></tr>
<tr><th>2</th><td>Apple</td><td>3</td><td>1.50</td><td>4.5</td><td> 1/2</td><td>3/15/23</td><td>0.25</td><td></td><td></td><td></td></tr>
<tr><th>3</th><td>Pear &lt;script&gt;|*x* &amp; [y](z)</td><td>2</td><td></td><td><code>=B3*C3</code></td><td></td><td></td><td></td><td></td><td></td><td></td></tr>
<tr><th>5</th><td></td><td></td><td></td><td></td><td></td><td></td><td></td><td></td><td></td><td></td></tr>
<tr><th>6</th><td rowspan="1" colspan="2" data-merge="A6:B6">merged</td><td></td><td></td><td></td><td></td><td></td><td></td><td></td><td></td></tr>
<tr><th>7</th><td>link</td><td></td><td></td><td></td><td></td><td></td><td></td><td></td><td></td><td></td></tr>
<tr><th>8</th><td></td><td></td><td></td><td></td><td></td><td></td><td></td><td></td><td></td><td></td></tr>
<tr><th>9</th><td></td><td></td><td></td><td></td><td></td><td></td><td></td><td></td><td></td><td></td></tr>
<tr><th>10</th><td></td><td></td><td></td><td></td><td></td><td></td><td></td><td></td><td></td><td></td></tr>
<tr><th>11</th><td></td><td></td><td></td><td></td><td></td><td></td><td></td><td></td><td></td><td></td></tr>
<tr><th>12</th><td></td><td></td><td></td><td></td><td></td><td></td><td></td><td></td><td></td><td></td></tr>
<tr><th>13</th><td></td><td></td><td></td><td></td><td></td><td></td><td></td><td></td><td></td><td></td></tr>
</tbody>
</table>

- <!-- xlsx-export:2 --> Table Sales at A1:D3: 1 header rows, 0 totals rows; columns Name, Qty, Price, Total
- <!-- xlsx-export:3 --> Link at A7: [https://example.com/?a=1&amp;b=2](https://example.com/?a=1&amp;b=2)
- <!-- xlsx-export:4 --> Picture Logo at H2:J6; alt text: Company &lt;logo&gt;
- <!-- xlsx-export:5 --> Chart Broken chart at K11; alt text: Sales by month

<!-- xlsx-export:6 -->
## Summary

<!-- xlsx-export:7 -->
|  | A |
| ---: | --- |
| 1 | 4.5 |
| 2 | 45000.5 |
| 3 | a\|b &lt;i&gt; |
| 5 | zero height |

<!-- xlsx-export:8 -->
## Dialog (dialogsheet)

## Defined names

- <!-- xlsx-export:9 --> Total: Data\!\$D\$2:\$D\$3
- <!-- xlsx-export:10 --> Local (Summary): Summary\!\$A\$1
