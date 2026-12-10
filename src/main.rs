#![cfg_attr(not(debug_assertions), windows_subsystem = "windows")]

mod app;
mod db;
mod models;
mod services;
mod ui;
mod utils;

use app::BarcodeApp;
use tracing_subscriber::EnvFilter;

fn main() -> eframe::Result<()> {
    tracing_subscriber::fmt()
        .with_env_filter(
            EnvFilter::try_from_default_env().unwrap_or_else(|_| EnvFilter::new("info")),
        )
        .init();

    let native_options = eframe::NativeOptions {
        viewport: eframe::egui::ViewportBuilder::default()
            .with_inner_size([1180.0, 740.0])
            .with_min_inner_size([960.0, 620.0])
            .with_title("Quản lý Barcode & Bệnh nhân - Khoa Xét Nghiệm"),
        ..Default::default()
    };

    eframe::run_native(
        "Quản lý Barcode & Bệnh nhân",
        native_options,
        Box::new(|cc| Ok(Box::new(BarcodeApp::new(cc)))),
    )
}
