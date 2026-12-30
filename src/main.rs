//! xlsxturbo CLI - High-performance CSV to XLSX converter
//!
//! Usage: xlsxturbo input.csv output.xlsx [--sheet-name "Sheet1"]

use clap::Parser;
use std::time::Instant;
use xlsxturbo_core::DateOrder;

/// The conversion was attempted and failed: an unreadable input, a path that
/// cannot be written, malformed CSV.
const EXIT_FAILURE: i32 = 1;

/// The command line itself was wrong. Matches what clap returns for the usage
/// errors it handles, so one value means one thing whoever caught the mistake.
const EXIT_USAGE: i32 = 2;

#[derive(Parser, Debug)]
#[command(name = "xlsxturbo")]
#[command(version)]
#[command(about = "Fast CSV to XLSX converter with automatic type detection")]
#[command(
    long_about = "Converts CSV files to Excel XLSX format with smart type inference:\n\
    - Numbers (integers, floats) -> Excel numbers\n\
    - Booleans (true/false) -> Excel booleans\n\
    - Dates (YYYY-MM-DD) -> Excel dates\n\
    - Datetimes (ISO 8601) -> Excel datetimes\n\
    - NaN/Inf -> Empty cells"
)]
struct Args {
    /// Input CSV file path
    input: String,

    /// Output XLSX file path
    output: String,

    /// Sheet name (default: "Sheet1")
    #[arg(short, long, default_value = "Sheet1")]
    sheet_name: String,

    /// Date order for ambiguous dates like 01-02-2024
    /// auto: ISO first, then European (DMY), then US (MDY)
    /// mdy/us: US format (01-02-2024 = January 2)
    /// dmy/eu/european: European format (01-02-2024 = February 1)
    #[arg(short, long, default_value = "auto")]
    date_order: String,

    /// Show progress information
    #[arg(short, long)]
    verbose: bool,

    /// Use multi-core parallel processing (faster for large files, uses more memory)
    #[arg(short, long)]
    parallel: bool,

    /// Count records first, then write rows without keeping the worksheet in memory
    #[arg(long)]
    streaming: bool,

    /// Zip compression level, 1 (fastest, largest file) to 9 (default: 6)
    #[arg(short, long, value_name = "LEVEL", default_value = "6", value_parser = parse_compression_level)]
    compression_level: u8,
}

/// Accept the documented zip levels and report an actionable usage error.
fn parse_compression_level(value: &str) -> Result<u8, String> {
    match value.parse::<u8>() {
        Ok(level) if (1..=9).contains(&level) => Ok(level),
        _ => Err(format!("must be an integer from 1 to 9, got '{}'", value)),
    }
}

fn main() {
    let args = Args::parse();

    let date_order = DateOrder::parse(&args.date_order).unwrap_or_else(|| {
        eprintln!(
            "Invalid date_order '{}'. Valid values: auto, mdy, us, dmy, eu, european",
            args.date_order
        );
        // 2, not 1: this is a usage error, and clap already exits 2 for the ones
        // it rejects itself (an unknown flag, a missing argument). Both exiting 1
        // made "you typed the command wrong" and "the conversion failed"
        // indistinguishable to a caller, and left the binary disagreeing with its
        // own argument parser about which is which. Exit 1 stays for a conversion
        // that was asked for correctly and failed. The CLI is outside the
        // stability promise (docs/stability.md), so this is free to change.
        std::process::exit(EXIT_USAGE);
    });

    if args.verbose {
        eprintln!("xlsxturbo - CSV to XLSX converter");
        eprintln!("Input:  {}", args.input);
        eprintln!("Output: {}", args.output);
        eprintln!("Sheet:  {}", args.sheet_name);
        eprintln!("Dates:  {:?}", date_order);
        eprintln!("Parallel: {}", args.parallel);
        eprintln!("Compression: {}", args.compression_level);
    }

    let start = Instant::now();

    let result = if args.streaming {
        xlsxturbo_core::stream_csv_to_path(
            &args.input,
            &args.output,
            &args.sheet_name,
            date_order,
            Some(args.compression_level),
            args.parallel,
        )
    } else if args.parallel {
        xlsxturbo_core::convert_csv_to_xlsx_parallel(
            &args.input,
            xlsxturbo_core::Destination::Path(&args.output),
            &args.sheet_name,
            date_order,
            Some(args.compression_level),
        )
    } else {
        xlsxturbo_core::convert_csv_to_xlsx(
            &args.input,
            xlsxturbo_core::Destination::Path(&args.output),
            &args.sheet_name,
            date_order,
            Some(args.compression_level),
        )
    };

    match result {
        Ok((rows, cols)) => {
            if args.verbose {
                let duration = start.elapsed();
                let secs = duration.as_secs_f64();
                let rows_per_sec = if secs > 0.0 {
                    format!("{:.0}", rows as f64 / secs)
                } else {
                    "instant".to_string()
                };
                eprintln!(
                    "Converted {} rows x {} cols in {:.2}s ({} rows/sec)",
                    rows, cols, secs, rows_per_sec
                );
            }
            println!("OK {} {}", rows, cols);
        }
        Err(e) => {
            eprintln!("Error: {}", e);
            std::process::exit(EXIT_FAILURE);
        }
    }
}
