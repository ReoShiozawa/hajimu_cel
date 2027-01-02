#include "jp_cel/cel.hpp"

#ifdef NDEBUG
#undef NDEBUG // Releaseでもassertが検証と準備処理を実行するようにする。
#endif
#include <cassert>
#include <chrono>
#include <cmath>
#include <cstdint>
#include <filesystem>
#include <fstream>
#include <iostream>
#include <limits>
#include <locale>
#include <string>
#include <vector>
#include <zlib.h>

namespace {

struct TestZipEntry {
    std::string name;
    std::string data;
    std::string compressed;
    uint32_t crc = 0;
    uint32_t local_offset = 0;
};

void write_u16(std::ostream& out, uint16_t value) {
    out.put(static_cast<char>(value & 0xff));
    out.put(static_cast<char>((value >> 8) & 0xff));
}

void write_u32(std::ostream& out, uint32_t value) {
    write_u16(out, static_cast<uint16_t>(value & 0xffff));
    write_u16(out, static_cast<uint16_t>((value >> 16) & 0xffff));
}

std::string deflate_raw(const std::string& data) {
    z_stream stream{};
    if (deflateInit2(&stream, Z_BEST_SPEED, Z_DEFLATED, -MAX_WBITS, 8, Z_DEFAULT_STRATEGY) != Z_OK) return {};
    std::string out;
    out.resize(compressBound(static_cast<uLong>(data.size())));
    stream.next_in = reinterpret_cast<Bytef*>(const_cast<char*>(data.data()));
    stream.avail_in = static_cast<uInt>(data.size());
    stream.next_out = reinterpret_cast<Bytef*>(out.data());
    stream.avail_out = static_cast<uInt>(out.size());
    int result = deflate(&stream, Z_FINISH);
    if (result != Z_STREAM_END) {
        deflateEnd(&stream);
        return {};
    }
    out.resize(stream.total_out);
    deflateEnd(&stream);
    return out;
}

void write_compressed_xlsx_fixture(const std::filesystem::path& path) {
    std::vector<TestZipEntry> entries = {
        {"[Content_Types].xml", R"(<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/></Types>)"},
        {"_rels/.rels", R"(<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>)"},
        {"xl/workbook.xml", R"(<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="入力" sheetId="1" r:id="rId7"/></sheets></workbook>)"},
        {"xl/_rels/workbook.xml.rels", R"(<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId7" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId8" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/></Relationships>)"},
        {"xl/sharedStrings.xml", R"(<?xml version="1.0" encoding="UTF-8"?><sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1" uniqueCount="1"><si><t>共有文字列</t></si></sst>)"},
        {"xl/worksheets/sheet1.xml", R"(<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1"><v>42</v></c></row></sheetData></worksheet>)"}
    };

    std::ofstream out(path, std::ios::binary);
    for (auto& entry : entries) {
        entry.compressed = deflate_raw(entry.data);
        entry.crc = static_cast<uint32_t>(::crc32(0L, reinterpret_cast<const Bytef*>(entry.data.data()), static_cast<uInt>(entry.data.size())));
        entry.local_offset = static_cast<uint32_t>(out.tellp());
        write_u32(out, 0x04034b50);
        write_u16(out, 20);
        write_u16(out, 0);
        write_u16(out, 8);
        write_u16(out, 0);
        write_u16(out, 0);
        write_u32(out, entry.crc);
        write_u32(out, static_cast<uint32_t>(entry.compressed.size()));
        write_u32(out, static_cast<uint32_t>(entry.data.size()));
        write_u16(out, static_cast<uint16_t>(entry.name.size()));
        write_u16(out, 0);
        out.write(entry.name.data(), static_cast<std::streamsize>(entry.name.size()));
        out.write(entry.compressed.data(), static_cast<std::streamsize>(entry.compressed.size()));
    }
    uint32_t central_offset = static_cast<uint32_t>(out.tellp());
    for (const auto& entry : entries) {
        write_u32(out, 0x02014b50);
        write_u16(out, 20);
        write_u16(out, 20);
        write_u16(out, 0);
        write_u16(out, 8);
        write_u16(out, 0);
        write_u16(out, 0);
        write_u32(out, entry.crc);
        write_u32(out, static_cast<uint32_t>(entry.compressed.size()));
        write_u32(out, static_cast<uint32_t>(entry.data.size()));
        write_u16(out, static_cast<uint16_t>(entry.name.size()));
        write_u16(out, 0);
        write_u16(out, 0);
        write_u16(out, 0);
        write_u16(out, 0);
        write_u32(out, 0);
        write_u32(out, entry.local_offset);
        out.write(entry.name.data(), static_cast<std::streamsize>(entry.name.size()));
    }
    uint32_t central_size = static_cast<uint32_t>(out.tellp()) - central_offset;
    write_u32(out, 0x06054b50);
    write_u16(out, 0);
    write_u16(out, 0);
    write_u16(out, static_cast<uint16_t>(entries.size()));
    write_u16(out, static_cast<uint16_t>(entries.size()));
    write_u32(out, central_size);
    write_u32(out, central_offset);
    write_u16(out, 0);
}

} // namespace

int main() {
    namespace fs = std::filesystem;
    fs::path out = fs::temp_directory_path() / "jp_cel_test.xlsx";
    fs::path csv = fs::temp_directory_path() / "jp_cel_test.csv";
    fs::path multiline_csv = fs::temp_directory_path() / "jp_cel_multiline_test.csv";
    fs::path compressed = fs::temp_directory_path() / "jp_cel_compressed_test.xlsx";

    int book = jp_cel::new_workbook();
    assert(book > 0);
    int sheet = jp_cel::add_sheet(book, "売上");
    assert(sheet > 0);
    assert(jp_cel::set_cell(sheet, "A1", jp_cel::make_text("商品")));
    assert(jp_cel::set_cell(sheet, "B1", jp_cel::make_text("売上")));
    assert(jp_cel::set_cell(sheet, "A2", jp_cel::make_text("りんご")));
    assert(jp_cel::set_cell(sheet, "B2", jp_cel::make_number(1200)));
    assert(jp_cel::set_formula(sheet, "B3", jp_cel::sum_formula("B2:B2")));
    assert(jp_cel::set_range_bold(sheet, "A1:B1", true));
    assert(jp_cel::set_range_font_color(sheet, "A1:B1", "#FFFFFF"));
    assert(jp_cel::set_range_background(sheet, "A1:B1", "#D9EAF7"));
    assert(jp_cel::set_range_centered(sheet, "A1:B1"));
    assert(jp_cel::set_range_wrap(sheet, "A1:B1", true));
    assert(jp_cel::set_column_width(sheet, "A", 18));
    assert(jp_cel::set_row_height(sheet, 1, 24));
    assert(jp_cel::range_row_count("A1:B3") == 3);
    assert(jp_cel::range_column_count("A1:B3") == 2);
    assert(jp_cel::used_range(sheet) == "A1:B3");
    assert(jp_cel::copy_range(sheet, "A1:B2", "D1"));
    auto copied = jp_cel::get_cell(sheet, "D1");
    assert(copied);
    assert(jp_cel::cell_value_to_string(*copied) == "商品");
    assert(jp_cel::insert_row(sheet, 2));
    auto shifted_row = jp_cel::get_cell(sheet, "A3");
    assert(shifted_row);
    assert(jp_cel::cell_value_to_string(*shifted_row) == "りんご");
    assert(jp_cel::delete_row(sheet, 2));
    auto restored_row = jp_cel::get_cell(sheet, "A2");
    assert(restored_row);
    assert(jp_cel::cell_value_to_string(*restored_row) == "りんご");
    assert(jp_cel::insert_column(sheet, "B"));
    auto shifted_col = jp_cel::get_cell(sheet, "C1");
    assert(shifted_col);
    assert(jp_cel::cell_value_to_string(*shifted_col) == "売上");
    assert(jp_cel::delete_column(sheet, "B"));
    assert(jp_cel::auto_width(sheet, "A:D"));
    assert(jp_cel::set_range_border(sheet, "A1:B3", "細線"));
    assert(jp_cel::merge_range(sheet, "A6:B6"));
    assert(jp_cel::unmerge_range(sheet, "A6:B6"));
    assert(jp_cel::merge_range(sheet, "A6:B6"));
    assert(jp_cel::set_filter(sheet, "A1:B3"));
    assert(jp_cel::clear_filter(sheet));
    assert(jp_cel::set_filter(sheet, "A1:B3"));

    std::vector<std::vector<jp_cel::CellValue>> scores = {
        {jp_cel::make_text("名前"), jp_cel::make_text("点数")},
        {jp_cel::make_text("低"), jp_cel::make_number(1)},
        {jp_cel::make_text("高"), jp_cel::make_number(3)},
        {jp_cel::make_text("中"), jp_cel::make_number(2)}
    };
    assert(jp_cel::set_range(sheet, "G1", scores));
    assert(jp_cel::make_table(sheet, "G1:H4", "点数表"));
    assert(jp_cel::sort_range(sheet, "G1:H4", "H", false));
    auto sorted_top = jp_cel::get_cell(sheet, "G2");
    auto sorted_bottom = jp_cel::get_cell(sheet, "G4");
    assert(sorted_top);
    assert(sorted_bottom);
    assert(jp_cel::cell_value_to_string(*sorted_top) == "高");
    assert(jp_cel::cell_value_to_string(*sorted_bottom) == "低");

    std::vector<std::vector<jp_cel::CellValue>> duplicates = {
        {jp_cel::make_text("名前"), jp_cel::make_text("点数")},
        {jp_cel::make_text("青木"), jp_cel::make_number(10)},
        {jp_cel::make_text("青木"), jp_cel::make_number(20)},
        {jp_cel::make_text("伊藤"), jp_cel::make_number(30)}
    };
    assert(jp_cel::set_range(sheet, "J1", duplicates));
    assert(jp_cel::remove_duplicates(sheet, "J1:K4", {1}));
    auto deduplicated = jp_cel::get_cell(sheet, "J3");
    auto removed_tail = jp_cel::get_cell(sheet, "J4");
    assert(deduplicated && jp_cel::cell_value_to_string(*deduplicated) == "伊藤");
    assert(removed_tail && removed_tail->kind == jp_cel::CellKind::Blank);
    assert(jp_cel::conditional_sum_formula("K2:K3", "J2:J3", "青木") == "=SUMIF(J2:J3,\"青木\",K2:K3)");
    assert(jp_cel::date_serial("1900-01-01") == 1);
    assert(jp_cel::date_serial("1900-03-01") == 61);
    assert(jp_cel::date_serial("2026-07-11") == 46214);
    assert(jp_cel::date_from_serial(60) == "1900-02-29");
    assert(jp_cel::date_from_serial(46214) == "2026-07-11");
    assert(jp_cel::date_serial("2026-02-30") == 0);
    assert(jp_cel::has_error());
    jp_cel::clear_error();
    assert(jp_cel::request_recalculation(book));

    assert(!jp_cel::set_cell(sheet, "XFE1", jp_cel::make_number(1)));
    assert(jp_cel::has_error());
    assert(!jp_cel::set_cell(sheet, "A1048577", jp_cel::make_number(1)));
    assert(!jp_cel::set_cell(sheet, "L1", jp_cel::make_number(std::numeric_limits<double>::infinity())));
    assert(jp_cel::add_sheet(book, "不正/シート") == 0);
    jp_cel::clear_error();

    int copied_sheet = jp_cel::duplicate_sheet(book, "売上", "コピー");
    assert(copied_sheet > 0);
    assert(jp_cel::rename_sheet(book, "コピー", "集計"));
    auto names = jp_cel::sheet_names(book);
    assert(names.size() == 2);
    assert(jp_cel::delete_sheet(book, "集計"));
    assert(jp_cel::save_workbook_as(book, out.string()));
    assert(jp_cel::set_cell(sheet, "A2", jp_cel::make_text("りんご")));
    assert(jp_cel::save_workbook(book));
    assert(fs::exists(out));
    assert(fs::file_size(out) > 0);

    // A directory is not a workbook destination; it and its contents must remain in place.
    const auto dir_target = out.parent_path() / "jp_cel_directory_save_test";
    assert(fs::create_directory(dir_target));
    { std::ofstream marker(dir_target / "marker"); marker << "kept"; }
    assert(!jp_cel::save_workbook_as(book, dir_target.string()));
    assert(fs::is_directory(dir_target) && fs::exists(dir_target / "marker"));
    fs::remove(dir_target / "marker");
    fs::remove(dir_target);
    assert(fs::exists(out));

    int reopened = jp_cel::open_workbook(out.string());
    assert(reopened > 0);
    int reopened_sheet = jp_cel::get_sheet(reopened, "売上");
    assert(reopened_sheet > 0);
    auto value = jp_cel::get_cell(reopened_sheet, "A1");
    assert(value);
    assert(jp_cel::cell_value_to_string(*value) == "商品");
    const jp_cel::Sheet* reopened_model = nullptr;
    for (const auto& current_book : jp_cel::registry().workbooks) {
        if (current_book.id != reopened) continue;
        assert(current_book.recalculate_on_open);
        for (const auto& current_sheet : current_book.sheets) {
            if (current_sheet.id == reopened_sheet) reopened_model = &current_sheet;
        }
    }
    assert(reopened_model);
    assert(reopened_model->row_heights.at(1) == 24);
    assert(!reopened_model->tables.empty());
    auto styled = reopened_model->cells.find({1, 1});
    assert(styled != reopened_model->cells.end());
    assert(styled->second.style.bold);
    assert(styled->second.style.wrap_text);
    assert(styled->second.style.horizontal_alignment == "center");
    assert(styled->second.style.font_color == "FFFFFFFF");

    auto table = jp_cel::get_range(reopened_sheet, "A1:B2");
    assert(table.size() == 2);
    assert(table[0].size() == 2);
    assert(jp_cel::write_csv(csv.string(), table));
    assert(fs::exists(csv));
    auto read = jp_cel::read_csv(csv.string());
    assert(read.size() == 2);

    {
        std::ofstream csv_out(multiline_csv, std::ios::binary);
        csv_out << "名前,メモ\r\n\"青木\",\"1行目\n2行目\"\r\n\"伊藤\",\"=1+1\"";
    }
    auto multiline = jp_cel::read_csv(multiline_csv.string());
    assert(multiline.size() == 3);
    assert(multiline[1].size() == 2);
    assert(jp_cel::cell_value_to_string(multiline[1][1]) == "1行目\n2行目");
    assert(multiline[2][1].kind == jp_cel::CellKind::Text);
    assert(jp_cel::cell_value_to_string(multiline[2][1]) == "=1+1");
    assert(jp_cel::write_csv(csv.string(), {{jp_cel::make_text("=1+1"), jp_cel::make_formula("=SUM(A1:A2)")}}));
    {
        std::ifstream safe_csv(csv, std::ios::binary);
        std::string line;
        std::getline(safe_csv, line);
        assert(line == "'=1+1,=SUM(A1:A2)");
    }
    // OSの言語設定に依存しない数値の往復。
    struct CommaPoint : std::numpunct<char> { char do_decimal_point() const override { return ','; } };
    auto prior_locale=std::locale::global(std::locale(std::locale::classic(),new CommaPoint));
    const double precise=std::nextafter(1.0,2.0);
    assert(jp_cel::cell_value_to_string(jp_cel::make_number(precise))=="1.0000000000000002");
    assert(jp_cel::write_csv(csv.string(),{{jp_cel::make_number(precise),jp_cel::make_number(-0.125)}}));
    auto numeric_roundtrip=jp_cel::read_csv(csv.string());
    assert(numeric_roundtrip[0][0].number==precise&&numeric_roundtrip[0][1].number==-0.125);
    // 不正な数値の保存を試しても、この既存内容はそのまま。
    assert(!jp_cel::write_csv(csv.string(),{{jp_cel::make_number(std::numeric_limits<double>::infinity())}}));
    assert(jp_cel::read_csv(csv.string())[0][0].number==precise);
    std::locale::global(prior_locale);


    {
        std::ofstream sample(multiline_csv, std::ios::binary);
        sample << "\xEF\xBB\xBF" "\"a,b\",c\r\n\"\"";
    }
    auto bom_csv = jp_cel::read_csv(multiline_csv.string());
    assert(bom_csv.size() == 2 && bom_csv[0].size() == 2);
    assert(jp_cel::cell_value_to_string(bom_csv[0][0]) == "a,b");
    assert(bom_csv[1].size() == 1 && jp_cel::cell_value_to_string(bom_csv[1][0]).empty());
    { std::ofstream f(multiline_csv); f << "\"a\"b,c"; }
    assert(jp_cel::read_csv(multiline_csv.string()).empty() && jp_cel::has_error());
    assert(jp_cel::set_cell(sheet, "Z1", jp_cel::make_text("before")));
    assert(!jp_cel::set_range(sheet, "Z1", {{jp_cel::make_text("after"),
            jp_cel::make_number(std::numeric_limits<double>::infinity())}}));
    assert(jp_cel::cell_value_to_string(*jp_cel::get_cell(sheet, "Z1")) == "before");

    write_compressed_xlsx_fixture(compressed);
    int compressed_book = jp_cel::open_workbook(compressed.string());
    assert(compressed_book > 0);
    int compressed_sheet = jp_cel::get_sheet(compressed_book, "入力");
    assert(compressed_sheet > 0);
    auto shared = jp_cel::get_cell(compressed_sheet, "A1");
    auto numeric = jp_cel::get_cell(compressed_sheet, "B1");
    assert(shared);
    assert(numeric);
    assert(jp_cel::cell_value_to_string(*shared) == "共有文字列");
    assert(jp_cel::cell_value_to_string(*numeric) == "42");

    // This subset also runs on hosted CI when a native interpreter is not installed.
    auto nonce=std::chrono::steady_clock::now().time_since_epoch().count();
    fs::path case_dir=fs::temp_directory_path()/("jp-cel-guarded-test-"+std::to_string(nonce));
    assert(fs::create_directory(case_dir)); // Never re-use an existing directory or document.
    fs::path checked=case_dir/"test.xlsx";
    int fresh=jp_cel::new_workbook();int part=jp_cel::add_sheet(fresh,"measurements");
    assert(jp_cel::append_rows(part,0,{{jp_cel::make_number(0),jp_cel::make_text("=literal")}}));
    assert(!jp_cel::append_rows(part,0,{{jp_cel::make_number(2)}}));
    assert(jp_cel::save_workbook_new(fresh,checked.string()));
    assert(!jp_cel::save_workbook_new(fresh,checked.string()));
    assert(jp_cel::close_workbook(fresh));
    int editor=jp_cel::open_workbook_locked(checked.string());assert(editor>0);
    assert(jp_cel::open_workbook_locked(checked.string())==0);
    assert(!jp_cel::save_workbook(editor));
    assert(jp_cel::commit_workbook_locked(editor));
    assert(!jp_cel::commit_workbook_locked(editor));
    fs::remove(checked);fs::remove(checked.string()+".jp-cel.lock");fs::remove(case_dir);

    jp_cel::close_workbook(book);
    jp_cel::close_workbook(reopened);
    jp_cel::close_workbook(compressed_book);
    fs::remove(out);
    fs::remove(csv);
    fs::remove(multiline_csv);
    fs::remove(compressed);
    std::cout << "jp-cel basic test passed\n";
    return 0;
}
