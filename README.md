# vn-admin-docgen

A lightweight Python CLI tool and structured AI prompt toolkit for generating Vietnamese administrative documents (`.docx`) compliant with **Decree 30/2020/NĐ-CP** formatting standards.

## Features

- **Standardized Page Setup**: Automatically configures A4 paper size, official margins (Top: 20mm, Bottom: 20mm, Left: 30mm, Right: 15mm), and `Times New Roman` typography.
- **Official Header & Footer Layout**: Builds borderless layout tables for issuing agency headers, national motto (*Quốc hiệu & Tiêu ngữ*), recipient lists (*Nơi nhận*), and signature blocks.
- **Structured AI Prompt Templates**: Includes reusable prompt frameworks in `prompts/` to draft official dispatches (*Công văn*), proposals (*Tờ trình*), and plans (*Kế hoạch*) consistently.

## Quick Start

1. Install dependencies:
   ```bash
   pip install -r requirements.txt
