// Three made-up files that don't quite match, so people can try the tool without their own data.
import { utils, write } from 'xlsx';
const day = v => ({ t: 'n', v, z: 'dd/mm/yyyy' });
const xlsx = rows => { const b = utils.book_new(); utils.book_append_sheet(b, utils.aoa_to_sheet(rows), 'Sales'); return write(b, { type: 'array', bookType: 'xlsx' }); };
export const samples = () => [
  new File([xlsx([['Tea shop sales, September'], [], ['Date', 'Item', 'Qty', 'Amount'], [day(46267), 'Masala tea', 42, 840], [day(46268), 'Coffee', 18, 540], [day(46269), 'Samosa', 35, 700], ['Total', '', 95, 2080]])], 'September.xlsx'),
  new File([xlsx([['Item', 'Date', 'Amount', 'Quantity', 'Paid by'], ['Masala tea', day(46297), 900, 45, 'UPI'], ['Coffee', day(46298), 600, 20, 'Cash'], ['Vada pav', day(46299), 750, 30, 'UPI']])], 'October.xlsx'),
  new File(['Date,Item,Qty,Amount\n02/11/2026,Masala tea,51,"₹1,020"\n03/11/2026,Coffee,22,660\n04/11/2026,Samosa,40,800\n'], 'November.csv', { type: 'text/csv' }),
];
