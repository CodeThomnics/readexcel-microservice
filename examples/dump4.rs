use calamine::{Reader, open_workbook_auto};
fn main() {
    let mut workbook = open_workbook_auto("Digtale Wedstrijdformulier Template.xlsx").unwrap();
    let sheet_name = workbook.sheet_names()[0].clone();
    let range = workbook.worksheet_range(&sheet_name).unwrap();

    // print row 8
    print!("Row 8: ");
    for c in 0..16 {
        print!("{:?} ", range.get((8, c)));
    }
    println!();
    // print row 9 (headers)
    print!("Row 9: ");
    for c in 0..16 {
        print!("{:?} ", range.get((9, c)));
    }
    println!();
    // print row 10 (first data row)
    print!("Row 10: ");
    for c in 0..16 {
        print!("{:?} ", range.get((10, c)));
    }
    println!();
}
