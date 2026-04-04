use polars::prelude::*;
fn main() {
    let v = AnyValue::String("Ontvangend");
    println!("val: {}", v.to_string());
}
