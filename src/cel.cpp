#include "jp_cel/cel.hpp"

#include <algorithm>
#include <charconv>
#include <locale>
#include "staged_output.hpp"
#include "document_lease.hpp"
#include <cmath>
#include <cctype>
#include <cstdint>
#include <cstdlib>
#include <cstring>
#include <functional>
#include <fstream>
#include <filesystem>
#include <iomanip>
#include <limits>
#include <regex>
#include <set>
#include <sstream>
#include <stdexcept>
#include <tuple>
#include <unordered_map>
#include <zlib.h>

namespace jp_cel {
namespace {

Registry g_registry;
std::map<int,std::unique_ptr<detail::DocumentLease>> edit_leases;

constexpr uint32_t ZIP_LOCAL_FILE_HEADER = 0x04034b50;
constexpr uint32_t ZIP_CENTRAL_DIRECTORY_HEADER = 0x02014b50;
constexpr uint32_t ZIP_END_OF_CENTRAL_DIRECTORY = 0x06054b50;
constexpr int XLSX_MAX_ROWS = 1048576;
constexpr int XLSX_MAX_COLUMNS = 16384;
constexpr size_t MAX_ARCHIVE_SIZE = 256ULL * 1024 * 1024;
constexpr size_t MAX_ENTRY_SIZE = 64ULL * 1024 * 1024;
constexpr size_t MAX_UNCOMPRESSED_SIZE = 512ULL * 1024 * 1024;
constexpr size_t MAX_ZIP_ENTRIES = 10000;
constexpr uint64_t MAX_OPERATION_CELLS = 10000000;

struct ZipEntry {
    std::string name;
    std::string data;
    uint32_t crc = 0;
    uint32_t local_offset = 0;
};

Workbook* find_workbook(int id) {
    for (auto& workbook : g_registry.workbooks) {
        if (workbook.id == id) return &workbook;
    }
    return nullptr;
}

Sheet* find_sheet(int id) {
    for (auto& workbook : g_registry.workbooks) {
        for (auto& sheet : workbook.sheets) {
            if (sheet.id == id) return &sheet;
        }
    }
    return nullptr;
}

Workbook* workbook_for_sheet(int sheet_id) {
    for (auto& workbook : g_registry.workbooks) {
        for (auto& sheet : workbook.sheets) {
            if (sheet.id == sheet_id) return &workbook;
        }
    }
    return nullptr;
}

void set_error(std::string message) {
    g_registry.last_error = std::move(message);
}

bool fail(std::string message) {
    set_error(std::move(message));
    return false;
}

size_t utf8_codepoint_count(const std::string& text) {
    return static_cast<size_t>(std::count_if(text.begin(), text.end(), [](unsigned char ch) {
        return (ch & 0xc0) != 0x80;
    }));
}

bool valid_sheet_name(const std::string& name) {
    if (name.empty() || utf8_codepoint_count(name) > 31 || name.front() == '\'' || name.back() == '\'') return false;
    return name.find_first_of("[]:*?/\\") == std::string::npos;
}

bool valid_table_name(const std::string& name) {
    if (name.empty() || name.size() > 255) return false;
    if (std::isdigit(static_cast<unsigned char>(name.front()))) return false;
    if (name.find_first_of("[]:*?/\\") != std::string::npos) return false;
    if (std::any_of(name.begin(), name.end(), [](unsigned char ch) { return std::isspace(ch); })) return false;
    return !parse_cell_address(name).has_value();
}

std::string trim(const std::string& value) {
    size_t start = 0;
    while (start < value.size() && std::isspace(static_cast<unsigned char>(value[start]))) start++;
    size_t end = value.size();
    while (end > start && std::isspace(static_cast<unsigned char>(value[end - 1]))) end--;
    return value.substr(start, end - start);
}

std::string uppercase(std::string value) {
    for (char& ch : value) ch = static_cast<char>(std::toupper(static_cast<unsigned char>(ch)));
    return value;
}

int column_number(const std::string& column) {
    int col = 0;
    for (char ch : uppercase(trim(column))) {
        if (ch < 'A' || ch > 'Z') return 0;
        if (col > (XLSX_MAX_COLUMNS - (ch - 'A' + 1)) / 26) return 0;
        col = col * 26 + (ch - 'A' + 1);
    }
    return col <= XLSX_MAX_COLUMNS ? col : 0;
}

std::optional<std::pair<int, int>> parse_column_range(const std::string& range) {
    std::string text = trim(range);
    auto colon = text.find(':');
    if (colon == std::string::npos) {
        int col = column_number(text);
        if (col <= 0) return std::nullopt;
        return std::pair<int, int>{col, col};
    }
    int left = column_number(text.substr(0, colon));
    int right = column_number(text.substr(colon + 1));
    if (left <= 0 || right <= 0) return std::nullopt;
    return std::pair<int, int>{std::min(left, right), std::max(left, right)};
}

std::string range_address(const RangeRef& range) {
    return cell_address(range.start_row, range.start_col) + ":" + cell_address(range.end_row, range.end_col);
}

bool same_range(const RangeRef& left, const RangeRef& right) {
    return left.start_row == right.start_row
        && left.start_col == right.start_col
        && left.end_row == right.end_row
        && left.end_col == right.end_col;
}

bool ranges_overlap(const RangeRef& left, const RangeRef& right) {
    return left.start_row <= right.end_row
        && left.end_row >= right.start_row
        && left.start_col <= right.end_col
        && left.end_col >= right.start_col;
}

uint64_t range_cell_count(const RangeRef& range) {
    return static_cast<uint64_t>(range.end_row - range.start_row + 1)
        * static_cast<uint64_t>(range.end_col - range.start_col + 1);
}

void insert_row_in_range(RangeRef& range, int row) {
    if (row <= range.start_row) {
        range.start_row++;
        range.end_row++;
    } else if (row <= range.end_row) {
        range.end_row++;
    }
}

bool delete_row_in_range(RangeRef& range, int row) {
    if (row < range.start_row) {
        range.start_row--;
        range.end_row--;
    } else if (row <= range.end_row) {
        range.end_row--;
    }
    return range.start_row <= range.end_row;
}

void insert_col_in_range(RangeRef& range, int col) {
    if (col <= range.start_col) {
        range.start_col++;
        range.end_col++;
    } else if (col <= range.end_col) {
        range.end_col++;
    }
}

bool delete_col_in_range(RangeRef& range, int col) {
    if (col < range.start_col) {
        range.start_col--;
        range.end_col--;
    } else if (col <= range.end_col) {
        range.end_col--;
    }
    return range.start_col <= range.end_col;
}

void update_ranges_for_insert_row(Sheet& sheet, int row) {
    for (auto& range : sheet.merged_ranges) insert_row_in_range(range, row);
    if (sheet.auto_filter) insert_row_in_range(*sheet.auto_filter, row);
    for (auto& table : sheet.tables) insert_row_in_range(table.range, row);
}

void update_ranges_for_delete_row(Sheet& sheet, int row) {
    sheet.merged_ranges.erase(std::remove_if(sheet.merged_ranges.begin(), sheet.merged_ranges.end(), [&](RangeRef& range) {
        return !delete_row_in_range(range, row);
    }), sheet.merged_ranges.end());
    if (sheet.auto_filter && !delete_row_in_range(*sheet.auto_filter, row)) sheet.auto_filter.reset();
    sheet.tables.erase(std::remove_if(sheet.tables.begin(), sheet.tables.end(), [&](TableRef& table) {
        return !delete_row_in_range(table.range, row);
    }), sheet.tables.end());
}

void update_ranges_for_insert_col(Sheet& sheet, int col) {
    for (auto& range : sheet.merged_ranges) insert_col_in_range(range, col);
    if (sheet.auto_filter) insert_col_in_range(*sheet.auto_filter, col);
    for (auto& table : sheet.tables) insert_col_in_range(table.range, col);
}

void update_ranges_for_delete_col(Sheet& sheet, int col) {
    sheet.merged_ranges.erase(std::remove_if(sheet.merged_ranges.begin(), sheet.merged_ranges.end(), [&](RangeRef& range) {
        return !delete_col_in_range(range, col);
    }), sheet.merged_ranges.end());
    if (sheet.auto_filter && !delete_col_in_range(*sheet.auto_filter, col)) sheet.auto_filter.reset();
    sheet.tables.erase(std::remove_if(sheet.tables.begin(), sheet.tables.end(), [&](TableRef& table) {
        return !delete_col_in_range(table.range, col);
    }), sheet.tables.end());
}

std::string xml_escape(const std::string& value) {
    std::string out;
    out.reserve(value.size());
    for (char ch : value) {
        if (ch == '&') out += "&amp;";
        else if (ch == '<') out += "&lt;";
        else if (ch == '>') out += "&gt;";
        else if (ch == '"') out += "&quot;";
        else if (ch == '\'') out += "&apos;";
        else out += ch;
    }
    return out;
}

std::string xml_unescape(std::string value) {
    const std::pair<const char*, const char*> replacements[] = {
        {"&lt;", "<"},
        {"&gt;", ">"},
        {"&quot;", "\""},
        {"&apos;", "'"},
        {"&amp;", "&"}
    };
    for (const auto& [from, to] : replacements) {
        size_t pos = 0;
        while ((pos = value.find(from, pos)) != std::string::npos) {
            value.replace(pos, std::strlen(from), to);
            pos += std::strlen(to);
        }
    }
    return value;
}

std::string attr_escape(const std::string& value) {
    return xml_escape(value);
}

std::string value_to_formula_text(const std::string& formula) {
    if (!formula.empty() && formula[0] == '=') return formula.substr(1);
    return formula;
}

std::string number_to_string(double value) {
    // ロケールに依存せず、同じFloat64へ復元できる最短表現を採用する。
    char buffer[64];
    auto r=std::to_chars(buffer,buffer+sizeof(buffer),value,std::chars_format::general);
    if(r.ec!=std::errc{}) throw std::runtime_error("数値を文字列化できません");
    return std::string(buffer,r.ptr);
}

bool parse_decimal(const std::string& text,double& value) {
    if(text.empty())return false;
    auto first=text.data(),last=first+text.size();
    if(*first=='+'){++first;if(first!=last&&(*first=='+'||*first=='-'))return false;}
    if(first==last)return false;
    auto r=std::from_chars(first,last,value,std::chars_format::general);
    return r.ec==std::errc{}&&r.ptr==last&&std::isfinite(value);
}

uint32_t crc32(const std::string& data) {
    static uint32_t table[256] = {};
    static bool ready = false;
    if (!ready) {
        for (uint32_t i = 0; i < 256; i++) {
            uint32_t c = i;
            for (int j = 0; j < 8; j++) {
                c = (c & 1) ? (0xedb88320u ^ (c >> 1)) : (c >> 1);
            }
            table[i] = c;
        }
        ready = true;
    }

    uint32_t c = 0xffffffffu;
    for (unsigned char ch : data) c = table[(c ^ ch) & 0xff] ^ (c >> 8);
    return c ^ 0xffffffffu;
}

void write_u16(detail::StagedOutput& out, uint16_t value) {
    out.put(static_cast<char>(value & 0xff));
    out.put(static_cast<char>((value >> 8) & 0xff));
}

void write_u32(detail::StagedOutput& out, uint32_t value) {
    write_u16(out, static_cast<uint16_t>(value & 0xffff));
    write_u16(out, static_cast<uint16_t>((value >> 16) & 0xffff));
}

bool write_zip(detail::StagedOutput& out, const std::string& path, std::vector<ZipEntry> entries) {
    if (entries.size() > MAX_ZIP_ENTRIES) return fail("xlsxの内部ファイル数が上限を超えています。");
    uint64_t total_size = 0;
    for (const auto& entry : entries) {
        if (entry.name.empty() || entry.name.size() > std::numeric_limits<uint16_t>::max()) {
            return fail("xlsxの内部ファイル名が正しくありません。");
        }
        if (entry.data.size() > std::numeric_limits<uint32_t>::max()) {
            return fail("xlsxの内部ファイルが大きすぎます: " + entry.name);
        }
        total_size += entry.data.size();
        if (total_size > std::numeric_limits<uint32_t>::max()) {
            return fail("xlsx全体がZIP32形式の上限を超えています。");
        }
    }
    if (!out) return fail("保存用の一時ファイルを作成できません: " + path);

    for (auto& entry : entries) {
        entry.crc = crc32(entry.data);
        entry.local_offset = static_cast<uint32_t>(out.tellp());
        write_u32(out, ZIP_LOCAL_FILE_HEADER);
        write_u16(out, 20);
        write_u16(out, 0);
        write_u16(out, 0); // store only. Excel can read uncompressed zip entries.
        write_u16(out, 0);
        write_u16(out, 0);
        write_u32(out, entry.crc);
        write_u32(out, static_cast<uint32_t>(entry.data.size()));
        write_u32(out, static_cast<uint32_t>(entry.data.size()));
        write_u16(out, static_cast<uint16_t>(entry.name.size()));
        write_u16(out, 0);
        out.write(entry.name.data(), static_cast<std::streamsize>(entry.name.size()));
        out.write(entry.data.data(), static_cast<std::streamsize>(entry.data.size()));
    }

    uint32_t central_offset = static_cast<uint32_t>(out.tellp());
    for (const auto& entry : entries) {
        write_u32(out, ZIP_CENTRAL_DIRECTORY_HEADER);
        write_u16(out, 20);
        write_u16(out, 20);
        write_u16(out, 0);
        write_u16(out, 0);
        write_u16(out, 0);
        write_u16(out, 0);
        write_u32(out, entry.crc);
        write_u32(out, static_cast<uint32_t>(entry.data.size()));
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

    write_u32(out, ZIP_END_OF_CENTRAL_DIRECTORY);
    write_u16(out, 0);
    write_u16(out, 0);
    write_u16(out, static_cast<uint16_t>(entries.size()));
    write_u16(out, static_cast<uint16_t>(entries.size()));
    write_u32(out, central_size);
    write_u32(out, central_offset);
    write_u16(out, 0);
    out.flush();
    if (!out) return fail("xlsxの書き込み中にエラーが発生しました: " + path);
    return true;
}

bool write_zip_atomic(const std::string& path, std::vector<ZipEntry> entries, bool replace=true, const detail::DocumentLease* lease=nullptr) {
    namespace fs = std::filesystem;
    try {
        std::u8string filename(path.begin(), path.end());
        fs::path target(filename);
        fs::path parent = target.has_parent_path() ? target.parent_path() : fs::path(".");
        std::error_code ec;
        auto state = fs::symlink_status(target, ec);
        if (ec && ec != std::errc::no_such_file_or_directory) return fail("保存先を確認できません: " + path);
        if (fs::exists(state) && !fs::is_regular_file(state)) return fail("保存先には通常ファイルを指定してください: " + path);

        detail::StagedOutput staged(parent);
        if (!write_zip(staged, path, std::move(entries))) return false;
        if (lease && (!lease->unchanged() || staged.tellp()>(16u<<20))) return fail("元文書が変化したか、編集用サイズ上限を超えています。");
        if (!staged.publish(target,replace)) return fail("既存ファイルを変更せず保存を中止しました: " + path);
        return true;
    } catch (const std::exception&) {
        return fail("一時ファイルを用意できません: " + path);
    }
}

uint16_t read_le16(const std::string& data, size_t offset) {
    if (offset + 2 > data.size()) return 0;
    return static_cast<unsigned char>(data[offset]) | (static_cast<unsigned char>(data[offset + 1]) << 8);
}

uint32_t read_le32(const std::string& data, size_t offset) {
    if (offset + 4 > data.size()) return 0;
    return static_cast<unsigned char>(data[offset])
        | (static_cast<unsigned char>(data[offset + 1]) << 8)
        | (static_cast<unsigned char>(data[offset + 2]) << 16)
        | (static_cast<unsigned char>(data[offset + 3]) << 24);
}

bool inflate_raw_deflate(const char* data, size_t compressed_size, size_t uncompressed_size, std::string& out) {
    out.assign(uncompressed_size, '\0');
    z_stream stream{};
    stream.next_in = reinterpret_cast<Bytef*>(const_cast<char*>(data));
    stream.avail_in = static_cast<uInt>(compressed_size);
    stream.next_out = reinterpret_cast<Bytef*>(out.data());
    stream.avail_out = static_cast<uInt>(out.size());
    if (inflateInit2(&stream, -MAX_WBITS) != Z_OK) return false;
    int result = inflate(&stream, Z_FINISH);
    inflateEnd(&stream);
    return result == Z_STREAM_END;
}

bool read_zip(const std::string& path, std::map<std::string, std::string>& entries) {
    std::ifstream in(path, std::ios::binary);
    if (!in) return fail("ファイルを開けません: " + path);
    in.seekg(0, std::ios::end);
    std::streamoff archive_size = in.tellg();
    if (archive_size < 0 || static_cast<uint64_t>(archive_size) > MAX_ARCHIVE_SIZE) {
        return fail("xlsxが大きすぎます。安全上の上限は256MBです。");
    }
    in.seekg(0, std::ios::beg);
    std::string bytes((std::istreambuf_iterator<char>(in)), std::istreambuf_iterator<char>());
    if (bytes.size() < 22) return fail("xlsxのZIP構造を読めません。");

    size_t eocd = std::string::npos;
    size_t search_start = bytes.size() > 66000 ? bytes.size() - 66000 : 0;
    for (size_t pos = bytes.size() - 22; pos + 4 > 3 && pos >= search_start; pos--) {
        if (read_le32(bytes, pos) == ZIP_END_OF_CENTRAL_DIRECTORY) {
            eocd = pos;
            break;
        }
        if (pos == 0) break;
    }
    if (eocd == std::string::npos) return fail("xlsxの中央ディレクトリが見つかりません。");

    uint16_t entry_count = read_le16(bytes, eocd + 10);
    if (entry_count > MAX_ZIP_ENTRIES) return fail("xlsxの内部ファイル数が多すぎます。");
    uint32_t central_offset = read_le32(bytes, eocd + 16);
    if (central_offset >= bytes.size()) return fail("xlsxの中央ディレクトリ位置が正しくありません。");
    size_t pos = central_offset;
    uint64_t total_uncompressed = 0;
    for (uint16_t i = 0; i < entry_count; i++) {
        if (pos + 46 > bytes.size() || read_le32(bytes, pos) != ZIP_CENTRAL_DIRECTORY_HEADER) {
            return fail("xlsxの中央ディレクトリを読めません。");
        }
        uint16_t method = read_le16(bytes, pos + 10);
        uint16_t flags = read_le16(bytes, pos + 8);
        uint32_t expected_crc = read_le32(bytes, pos + 16);
        uint32_t compressed_size = read_le32(bytes, pos + 20);
        uint32_t uncompressed_size = read_le32(bytes, pos + 24);
        uint16_t name_len = read_le16(bytes, pos + 28);
        uint16_t extra_len = read_le16(bytes, pos + 30);
        uint16_t comment_len = read_le16(bytes, pos + 32);
        uint32_t local_offset = read_le32(bytes, pos + 42);
        if (pos + 46 + name_len + extra_len + comment_len > bytes.size()) return fail("xlsxのファイル名を読めません。");
        std::string name = bytes.substr(pos + 46, name_len);
        pos += 46 + name_len + extra_len + comment_len;

        if ((flags & 0x1) != 0) return fail("暗号化されたxlsxには対応していません: " + name);
        if (uncompressed_size > MAX_ENTRY_SIZE) return fail("xlsxの内部ファイルが大きすぎます: " + name);
        total_uncompressed += uncompressed_size;
        if (total_uncompressed > MAX_UNCOMPRESSED_SIZE) return fail("xlsxの展開後サイズが安全上の上限を超えています。");

        if (local_offset + 30 > bytes.size() || read_le32(bytes, local_offset) != ZIP_LOCAL_FILE_HEADER) {
            return fail("xlsxのローカルヘッダーを読めません: " + name);
        }
        uint16_t local_name_len = read_le16(bytes, local_offset + 26);
        uint16_t local_extra_len = read_le16(bytes, local_offset + 28);
        size_t data_offset = local_offset + 30 + local_name_len + local_extra_len;
        if (data_offset + compressed_size > bytes.size()) return fail("xlsxのデータを読めません: " + name);

        if (method == 0) {
            entries[name] = bytes.substr(data_offset, compressed_size);
        } else if (method == 8) {
            std::string inflated;
            if (!inflate_raw_deflate(bytes.data() + data_offset, compressed_size, uncompressed_size, inflated)) {
                return fail("xlsxの圧縮データを展開できません: " + name);
            }
            entries[name] = std::move(inflated);
        } else {
            return fail("未対応のZIP圧縮方式です: " + std::to_string(method));
        }
        if (entries[name].size() != uncompressed_size || crc32(entries[name]) != expected_crc) {
            return fail("xlsxの内部ファイルが破損しています: " + name);
        }
    }
    return true;
}

std::string content_types_xml(int sheet_count, int table_count) {
    std::ostringstream xml;
    xml.imbue(std::locale::classic());
    xml << R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>)"
        << R"(<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">)"
        << R"(<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>)"
        << R"(<Default Extension="xml" ContentType="application/xml"/>)"
        << R"(<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>)"
        << R"(<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>)";
    for (int i = 1; i <= sheet_count; i++) {
        xml << R"(<Override PartName="/xl/worksheets/sheet)" << i
            << R"(.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>)";
    }
    for (int i = 1; i <= table_count; i++) {
        xml << R"(<Override PartName="/xl/tables/table)" << i
            << R"(.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>)";
    }
    xml << R"(<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>)"
        << R"(<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>)"
        << R"(</Types>)";
    return xml.str();
}

std::string root_rels_xml() {
    return R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>)"
           R"(<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">)"
           R"(<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>)"
           R"(<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>)"
           R"(<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>)"
           R"(</Relationships>)";
}

std::string workbook_xml(const Workbook& workbook) {
    std::ostringstream xml;
    xml.imbue(std::locale::classic());
    xml << R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>)"
        << R"(<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" )"
        << R"(xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>)";
    for (size_t i = 0; i < workbook.sheets.size(); i++) {
        xml << R"(<sheet name=")" << attr_escape(workbook.sheets[i].name)
            << R"(" sheetId=")" << (i + 1) << R"(" r:id="rId)" << (i + 1) << R"("/>)";
    }
    xml << R"(</sheets>)";
    if (workbook.recalculate_on_open) {
        xml << R"(<calcPr calcId="0" fullCalcOnLoad="1" forceFullCalc="1"/>)";
    }
    xml << R"(</workbook>)";
    return xml.str();
}

std::string workbook_rels_xml(int sheet_count) {
    std::ostringstream xml;
    xml.imbue(std::locale::classic());
    xml << R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>)"
        << R"(<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">)";
    for (int i = 1; i <= sheet_count; i++) {
        xml << R"(<Relationship Id="rId)" << i
            << R"(" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet)"
            << i << R"(.xml"/>)";
    }
    xml << R"(<Relationship Id="rId)" << (sheet_count + 1)
        << R"(" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>)"
        << R"(</Relationships>)";
    return xml.str();
}

std::string core_props_xml() {
    return R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>)"
           R"(<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" )"
           R"(xmlns:dc="http://purl.org/dc/elements/1.1/" )"
           R"(xmlns:dcterms="http://purl.org/dc/terms/" )"
           R"(xmlns:dcmitype="http://purl.org/dc/dcmitype/" )"
           R"(xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">)"
           R"(<dc:creator>jp-cel</dc:creator><cp:lastModifiedBy>jp-cel</cp:lastModifiedBy>)"
           R"(</cp:coreProperties>)";
}

std::string app_props_xml() {
    return R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>)"
           R"(<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" )"
           R"(xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">)"
           R"(<Application>jp-cel</Application></Properties>)";
}

std::string normalize_color(std::string color) {
    color = trim(color);
    if (!color.empty() && color[0] == '#') color.erase(color.begin());
    if (color.size() == 6) return "FF" + uppercase(color);
    if (color.size() == 8) return uppercase(color);
    return "";
}

struct StyleBook {
    std::map<CellStyle, int, bool(*)(const CellStyle&, const CellStyle&)> ids;
    std::vector<CellStyle> styles;
    StyleBook()
        : ids([](const CellStyle& a, const CellStyle& b) {
            if (a.bold != b.bold) return a.bold < b.bold;
            if (a.wrap_text != b.wrap_text) return a.wrap_text < b.wrap_text;
            if (a.background != b.background) return a.background < b.background;
            if (a.font_color != b.font_color) return a.font_color < b.font_color;
            if (a.number_format != b.number_format) return a.number_format < b.number_format;
            if (a.border != b.border) return a.border < b.border;
            return a.horizontal_alignment < b.horizontal_alignment;
        }) {
        add({});
    }
    int add(const CellStyle& style) {
        auto found = ids.find(style);
        if (found != ids.end()) return found->second;
        int id = static_cast<int>(styles.size());
        styles.push_back(style);
        ids.emplace(style, id);
        return id;
    }
};

StyleBook collect_styles(const Workbook& workbook) {
    StyleBook book;
    for (const auto& sheet : workbook.sheets) {
        for (const auto& [_, cell] : sheet.cells) {
            book.add(cell.style);
        }
    }
    return book;
}

std::string styles_xml(const StyleBook& book) {
    using FontKey = std::pair<bool, std::string>;
    std::vector<FontKey> fonts = {{false, ""}};
    std::vector<std::string> backgrounds;
    std::vector<std::string> number_formats;
    for (const auto& style : book.styles) {
        FontKey font = {style.bold, normalize_color(style.font_color)};
        if (std::find(fonts.begin(), fonts.end(), font) == fonts.end()) fonts.push_back(font);
        std::string bg = normalize_color(style.background);
        if (!bg.empty() && std::find(backgrounds.begin(), backgrounds.end(), bg) == backgrounds.end()) backgrounds.push_back(bg);
        if (!style.number_format.empty() && std::find(number_formats.begin(), number_formats.end(), style.number_format) == number_formats.end()) number_formats.push_back(style.number_format);
    }
    auto fill_id = [&](const std::string& color) {
        std::string normalized = normalize_color(color);
        if (normalized.empty()) return 0;
        auto found = std::find(backgrounds.begin(), backgrounds.end(), normalized);
        return found == backgrounds.end() ? 0 : static_cast<int>(found - backgrounds.begin()) + 2;
    };
    auto font_id = [&](const CellStyle& style) {
        FontKey font = {style.bold, normalize_color(style.font_color)};
        auto found = std::find(fonts.begin(), fonts.end(), font);
        return found == fonts.end() ? 0 : static_cast<int>(found - fonts.begin());
    };
    auto num_fmt_id = [&](const std::string& format) {
        if (format.empty()) return 0;
        auto found = std::find(number_formats.begin(), number_formats.end(), format);
        return found == number_formats.end() ? 0 : 164 + static_cast<int>(found - number_formats.begin());
    };

    std::ostringstream xml;
    xml.imbue(std::locale::classic());
    xml << R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>)"
        << R"(<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">)";
    if (!number_formats.empty()) {
        xml << R"(<numFmts count=")" << number_formats.size() << R"(">)";
        for (size_t i = 0; i < number_formats.size(); i++) {
            xml << R"(<numFmt numFmtId=")" << (164 + i) << R"(" formatCode=")" << attr_escape(number_formats[i]) << R"("/>)";
        }
        xml << R"(</numFmts>)";
    }
    xml << R"(<fonts count=")" << fonts.size() << R"(">)";
    for (const auto& [bold, color] : fonts) {
        xml << R"(<font>)";
        if (bold) xml << R"(<b/>)";
        if (!color.empty()) xml << R"(<color rgb=")" << color << R"("/>)";
        xml << R"(<sz val="11"/><name val="Calibri"/></font>)";
    }
    xml << R"(</fonts>)";
    xml << R"(<fills count=")" << (backgrounds.size() + 2) << R"(">)"
        << R"(<fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>)";
    for (const auto& background : backgrounds) {
        xml << R"(<fill><patternFill patternType="solid"><fgColor rgb=")" << background
            << R"("/><bgColor indexed="64"/></patternFill></fill>)";
    }
    xml << R"(</fills>)"
        << R"(<borders count="2">)"
        << R"(<border><left/><right/><top/><bottom/><diagonal/></border>)"
        << R"(<border><left style="thin"><color auto="1"/></left><right style="thin"><color auto="1"/></right><top style="thin"><color auto="1"/></top><bottom style="thin"><color auto="1"/></bottom><diagonal/></border>)"
        << R"(</borders>)"
        << R"(<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>)"
        << R"(<cellXfs count=")" << book.styles.size() << R"(">)";
    for (const auto& style : book.styles) {
        int font = font_id(style);
        int fill = fill_id(style.background);
        int numfmt = num_fmt_id(style.number_format);
        int border = style.border.empty() ? 0 : 1;
        xml << R"(<xf numFmtId=")" << numfmt << R"(" fontId=")" << font << R"(" fillId=")"
            << fill << R"(" borderId=")" << border << R"(" xfId="0")";
        if (numfmt != 0) xml << R"( applyNumberFormat="1")";
        if (font != 0) xml << R"( applyFont="1")";
        if (fill != 0) xml << R"( applyFill="1")";
        if (border != 0) xml << R"( applyBorder="1")";
        bool has_alignment = !style.horizontal_alignment.empty() || style.wrap_text;
        if (has_alignment) {
            xml << R"( applyAlignment="1"><alignment)";
            if (!style.horizontal_alignment.empty()) {
                xml << R"( horizontal=")" << attr_escape(style.horizontal_alignment) << R"(")";
            }
            if (style.wrap_text) xml << R"( wrapText="1")";
            xml << R"(/></xf>)";
        } else {
            xml << R"(/>)";
        }
    }
    xml << R"(</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>)"
        << R"(</styleSheet>)";
    return xml.str();
}

std::string sheet_xml(const Sheet& sheet, StyleBook& styles, const std::vector<int>& table_ids) {
    std::map<int, std::vector<std::pair<int, const Cell*>>> rows;
    for (const auto& [coord, cell] : sheet.cells) {
        rows[coord.first].push_back({coord.second, &cell});
        styles.add(cell.style);
    }
    for (const auto& [row, _] : sheet.row_heights) rows[row];
    for (auto& [_, cells] : rows) {
        std::sort(cells.begin(), cells.end(), [](const auto& a, const auto& b) { return a.first < b.first; });
    }

    std::ostringstream xml;
    xml.imbue(std::locale::classic());
    xml << R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>)"
        << R"(<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" )"
        << R"(xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">)";
    if (!sheet.column_widths.empty()) {
        xml << R"(<cols>)";
        for (const auto& [col, width] : sheet.column_widths) {
            xml << R"(<col min=")" << col << R"(" max=")" << col << R"(" width=")" << width << R"(" customWidth="1"/>)";
        }
        xml << R"(</cols>)";
    }
    xml << R"(<sheetData>)";
    for (const auto& [row, cells] : rows) {
        xml << R"(<row r=")" << row << R"(")";
        auto height = sheet.row_heights.find(row);
        if (height != sheet.row_heights.end()) {
            xml << R"( ht=")" << height->second << R"(" customHeight="1")";
        }
        xml << ">";
        for (const auto& [col, cell] : cells) {
            std::string addr = cell_address(row, col);
            int style_id = styles.add(cell->style);
            xml << R"(<c r=")" << addr << R"(")";
            if (style_id != 0) xml << R"( s=")" << style_id << R"(")";
            if (cell->value.kind == CellKind::Text) {
                xml << R"( t="inlineStr"><is><t>)" << xml_escape(cell->value.text) << R"(</t></is></c>)";
            } else if (cell->value.kind == CellKind::Boolean) {
                xml << R"( t="b"><v>)" << (cell->value.boolean ? "1" : "0") << R"(</v></c>)";
            } else if (cell->value.kind == CellKind::Formula) {
                xml << R"(><f>)" << xml_escape(value_to_formula_text(cell->value.text)) << R"(</f></c>)";
            } else if (cell->value.kind == CellKind::Number) {
                xml << R"(><v>)" << number_to_string(cell->value.number) << R"(</v></c>)";
            } else {
                xml << R"(/>)";
            }
        }
        xml << R"(</row>)";
    }
    xml << R"(</sheetData>)";
    if (!sheet.merged_ranges.empty()) {
        xml << R"(<mergeCells count=")" << sheet.merged_ranges.size() << R"(">)";
        for (const auto& range : sheet.merged_ranges) {
            xml << R"(<mergeCell ref=")" << range_address(range) << R"("/>)";
        }
        xml << R"(</mergeCells>)";
    }
    if (sheet.auto_filter) {
        xml << R"(<autoFilter ref=")" << range_address(*sheet.auto_filter) << R"("/>)";
    }
    if (!table_ids.empty()) {
        xml << R"(<tableParts count=")" << table_ids.size() << R"(">)";
        for (size_t i = 0; i < table_ids.size(); i++) {
            xml << R"(<tablePart r:id="rId)" << (i + 1) << R"("/>)";
        }
        xml << R"(</tableParts>)";
    }
    xml << R"(</worksheet>)";
    return xml.str();
}

std::vector<std::string> table_column_names(const Sheet& sheet, const TableRef& table) {
    std::vector<std::string> names;
    std::set<std::string> used;
    for (int col = table.range.start_col; col <= table.range.end_col; col++) {
        std::string base;
        auto found = sheet.cells.find({table.range.start_row, col});
        if (found != sheet.cells.end()) base = trim(cell_value_to_string(found->second.value));
        if (base.empty()) base = "列" + std::to_string(col - table.range.start_col + 1);
        std::string name = base;
        int suffix = 2;
        while (used.count(name)) name = base + "_" + std::to_string(suffix++);
        used.insert(name);
        names.push_back(std::move(name));
    }
    return names;
}

std::string table_xml(const Sheet& sheet, const TableRef& table, int table_id) {
    auto columns = table_column_names(sheet, table);
    std::ostringstream xml;
    xml.imbue(std::locale::classic());
    xml << R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>)"
        << R"(<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id=")" << table_id
        << R"(" name=")" << attr_escape(table.name) << R"(" displayName=")" << attr_escape(table.name)
        << R"(" ref=")" << range_address(table.range) << R"(" totalsRowShown="0">)"
        << R"(<autoFilter ref=")" << range_address(table.range) << R"("/>)"
        << R"(<tableColumns count=")" << columns.size() << R"(">)";
    for (size_t i = 0; i < columns.size(); i++) {
        xml << R"(<tableColumn id=")" << (i + 1) << R"(" name=")" << attr_escape(columns[i]) << R"("/>)";
    }
    xml << R"(</tableColumns>)"
        << R"(<tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/>)"
        << R"(</table>)";
    return xml.str();
}

std::string table_relationships_xml(const std::vector<int>& table_ids) {
    std::ostringstream xml;
    xml.imbue(std::locale::classic());
    xml << R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>)"
        << R"(<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">)";
    for (size_t i = 0; i < table_ids.size(); i++) {
        xml << R"(<Relationship Id="rId)" << (i + 1)
            << R"(" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table)"
            << table_ids[i] << R"(.xml"/>)";
    }
    xml << R"(</Relationships>)";
    return xml.str();
}

std::vector<ZipEntry> build_xlsx_entries(Workbook& workbook) {
    if (workbook.sheets.empty()) {
        Sheet sheet;
        sheet.id = g_registry.next_sheet_id++;
        sheet.workbook_id = workbook.id;
        sheet.name = "Sheet1";
        workbook.sheets.push_back(std::move(sheet));
    }

    StyleBook styles = collect_styles(workbook);
    std::vector<std::string> sheet_xmls;
    std::vector<std::vector<int>> sheet_table_ids(workbook.sheets.size());
    int next_table_id = 1;
    for (size_t i = 0; i < workbook.sheets.size(); i++) {
        for (size_t j = 0; j < workbook.sheets[i].tables.size(); j++) {
            sheet_table_ids[i].push_back(next_table_id++);
        }
        sheet_xmls.push_back(sheet_xml(workbook.sheets[i], styles, sheet_table_ids[i]));
    }

    std::vector<ZipEntry> entries = {
        {"[Content_Types].xml", content_types_xml(static_cast<int>(workbook.sheets.size()), next_table_id - 1)},
        {"_rels/.rels", root_rels_xml()},
        {"docProps/core.xml", core_props_xml()},
        {"docProps/app.xml", app_props_xml()},
        {"xl/workbook.xml", workbook_xml(workbook)},
        {"xl/_rels/workbook.xml.rels", workbook_rels_xml(static_cast<int>(workbook.sheets.size()))},
        {"xl/styles.xml", styles_xml(styles)}
    };
    for (size_t i = 0; i < sheet_xmls.size(); i++) {
        entries.push_back({"xl/worksheets/sheet" + std::to_string(i + 1) + ".xml", sheet_xmls[i]});
        if (!sheet_table_ids[i].empty()) {
            entries.push_back({"xl/worksheets/_rels/sheet" + std::to_string(i + 1) + ".xml.rels", table_relationships_xml(sheet_table_ids[i])});
            for (size_t j = 0; j < sheet_table_ids[i].size(); j++) {
                int id = sheet_table_ids[i][j];
                entries.push_back({"xl/tables/table" + std::to_string(id) + ".xml", table_xml(workbook.sheets[i], workbook.sheets[i].tables[j], id)});
            }
        }
    }
    return entries;
}

Cell& ensure_cell(Sheet& sheet, int row, int col) {
    return sheet.cells[{row, col}];
}

bool apply_style_range(int sheet_id, const std::string& range, const std::function<void(CellStyle&)>& apply) {
    clear_error();
    Sheet* sheet = find_sheet(sheet_id);
    if (!sheet) return fail("シートが見つかりません。");
    auto parsed = parse_range(range);
    if (!parsed) return fail("範囲が正しくありません: " + range);
    if (range_cell_count(*parsed) > MAX_OPERATION_CELLS) return fail("一度に操作できるセル数は1000万セルまでです。");
    for (int row = parsed->start_row; row <= parsed->end_row; row++) {
        for (int col = parsed->start_col; col <= parsed->end_col; col++) {
            apply(ensure_cell(*sheet, row, col).style);
        }
    }
    if (Workbook* workbook = workbook_for_sheet(sheet_id)) workbook->dirty = true;
    return true;
}

std::string csv_escape(const std::string& value) {
    if (value.find_first_of(",\"\n\r") == std::string::npos) return value;
    std::string out = "\"";
    for (char ch : value) {
        if (ch == '"') out += "\"\"";
        else out += ch;
    }
    out += '"';
    return out;
}

std::string csv_output_value(const CellValue& value,bool spreadsheet) {
    std::string text = cell_value_to_string(value);
    if(spreadsheet && !text.empty() && (value.kind==CellKind::Text||value.kind==CellKind::Formula))return "'"+text;
    if (value.kind == CellKind::Text && !text.empty()
        && (text[0] == '=' || text[0] == '+' || text[0] == '-' || text[0] == '@')) {
        return "'" + text;
    }
    return text;
}

bool parse_csv_stream(std::istream& in, std::vector<std::vector<std::string>>& rows) {
    std::vector<std::string> row;
    std::string field;
    bool quoted = false;
    bool record_started = false;
    bool closed_quote = false;
    char ch;
    auto finish_field = [&]() {
        closed_quote = false;
        row.push_back(std::move(field));
        field.clear();
    };
    auto finish_row = [&]() {
        finish_field();
        record_started = false;
        rows.push_back(std::move(row));
        row.clear();
    };

    size_t finished_cells = 0;
    while (in.get(ch)) {
        // Convert limits into admission checks, before accumulating entire oversized tables.
        if (rows.size() >= static_cast<size_t>(XLSX_MAX_ROWS)) return fail("CSVの行数が上限を超えています。");
        record_started = true;
        if (quoted) {
            if (ch == '"') {
                if (in.peek() == '"') {
                    in.get(ch);
                    field += '"';
                } else {
                    quoted = false;
                    closed_quote = true;
                }
            } else {
                field += ch;
            }
            continue;
        }
        if (ch == ',' || ch == '\r' || ch == '\n') {
            if (row.size() >= static_cast<size_t>(XLSX_MAX_COLUMNS) || finished_cells >= MAX_OPERATION_CELLS)
                return fail("CSVのセル数または列数が上限を超えています。");
            ++finished_cells;
        }
        if (closed_quote && ch != ',' && ch != '\r' && ch != '\n')
            return fail("CSVの閉じ引用符の後には区切りが必要です。");
        if (ch == '"' && field.empty()) {
            quoted = true;
        } else if (ch == ',') {
            finish_field();
        } else if (ch == '\n') {
            finish_row();
        } else if (ch == '\r') {
            if (in.peek() == '\n') in.get(ch);
            finish_row();
        } else if (ch == '"') {
            return fail("CSVの引用符の位置が不正です。");
        } else {
            field += ch;
        }
    }
    if (in.bad()) return fail("CSVの読込中にエラーが発生しました。");
    if (quoted) return fail("CSVの引用符が閉じられていません。");
    if (record_started) {
        if (row.size() >= static_cast<size_t>(XLSX_MAX_COLUMNS) || finished_cells >= MAX_OPERATION_CELLS)
            return fail("CSVのセル数または列数が上限を超えています。");
        finish_row();
    }
    return true;
}

CellValue parse_text_value(const std::string& text) {
    std::string trimmed = trim(text);
    if (trimmed == "真" || trimmed == "true" || trimmed == "TRUE") return make_bool(true);
    if (trimmed == "偽" || trimmed == "false" || trimmed == "FALSE") return make_bool(false);
    // 数式は明示的な<f>要素だけで認識し、数値欄から推論しない。
    double value=0;
    if(parse_decimal(trimmed,value))return make_number(value);
    return make_text(text);
}

CellValue parse_csv_value(const std::string& text) {
    std::string trimmed = trim(text);
    if (trimmed == "真" || trimmed == "true" || trimmed == "TRUE") return make_bool(true);
    if (trimmed == "偽" || trimmed == "false" || trimmed == "FALSE") return make_bool(false);
    double value=0;
    if(parse_decimal(trimmed,value))return make_number(value);
    // CSV由来の =、+、-、@ は数式として解釈せず、文字列のまま安全に取り込む。
    return make_text(text);
}

std::string attr_value(const std::string& attrs, const std::string& name) {
    std::regex attr_re(name + "\\s*=\\s*\"([^\"]*)\"");
    std::smatch match;
    return std::regex_search(attrs, match, attr_re) ? match[1].str() : "";
}

std::vector<std::string> parse_shared_strings(const std::map<std::string, std::string>& entries) {
    std::vector<std::string> values;
    auto found = entries.find("xl/sharedStrings.xml");
    if (found == entries.end()) return values;
    std::regex si_re(R"CEL(<si[^>]*>([\s\S]*?)</si>)CEL", std::regex::icase);
    std::regex t_re(R"CEL(<t[^>]*>([\s\S]*?)</t>)CEL", std::regex::icase);
    auto begin = std::sregex_iterator(found->second.begin(), found->second.end(), si_re);
    auto end = std::sregex_iterator();
    for (auto it = begin; it != end; ++it) {
        std::string si = (*it)[1].str();
        std::string text;
        auto t_begin = std::sregex_iterator(si.begin(), si.end(), t_re);
        for (auto ti = t_begin; ti != end; ++ti) text += xml_unescape((*ti)[1].str());
        values.push_back(text);
    }
    return values;
}

std::map<std::string, std::string> parse_workbook_relationships(const std::map<std::string, std::string>& entries) {
    std::map<std::string, std::string> rels;
    auto found = entries.find("xl/_rels/workbook.xml.rels");
    if (found == entries.end()) return rels;
    std::regex rel_re(R"CEL(<Relationship\b([^>]*)/?>)CEL", std::regex::icase);
    auto begin = std::sregex_iterator(found->second.begin(), found->second.end(), rel_re);
    auto end = std::sregex_iterator();
    for (auto it = begin; it != end; ++it) {
        std::string attrs = (*it)[1].str();
        std::string id = attr_value(attrs, "Id");
        std::string target = attr_value(attrs, "Target");
        std::string type = attr_value(attrs, "Type");
        if (id.empty() || target.empty() || type.find("worksheet") == std::string::npos) continue;
        if (target.rfind("/", 0) == 0) target.erase(target.begin());
        else if (target.rfind("xl/", 0) != 0) target = "xl/" + target;
        rels[id] = target;
    }
    return rels;
}

std::string xml_section(const std::string& xml, const std::string& tag) {
    std::regex section_re("<" + tag + R"(\b[^>]*>([\s\S]*?)</)" + tag + ">", std::regex::icase);
    std::smatch match;
    return std::regex_search(xml, match, section_re) ? match[1].str() : "";
}

std::vector<CellStyle> parse_styles(const std::map<std::string, std::string>& entries) {
    std::vector<CellStyle> styles = {CellStyle{}};
    auto found = entries.find("xl/styles.xml");
    if (found == entries.end()) return styles;
    const std::string& xml = found->second;

    std::map<int, std::string> number_formats;
    std::regex num_fmt_re(R"CEL(<numFmt\b([^>]*)/?>)CEL", std::regex::icase);
    for (auto it = std::sregex_iterator(xml.begin(), xml.end(), num_fmt_re); it != std::sregex_iterator(); ++it) {
        int id = std::atoi(attr_value((*it)[1].str(), "numFmtId").c_str());
        number_formats[id] = xml_unescape(attr_value((*it)[1].str(), "formatCode"));
    }

    struct FontInfo { bool bold = false; std::string color; };
    std::vector<FontInfo> fonts;
    std::string fonts_xml = xml_section(xml, "fonts");
    std::regex font_re(R"CEL(<font\b[^>]*>([\s\S]*?)</font>)CEL", std::regex::icase);
    for (auto it = std::sregex_iterator(fonts_xml.begin(), fonts_xml.end(), font_re); it != std::sregex_iterator(); ++it) {
        FontInfo font;
        std::string body = (*it)[1].str();
        font.bold = std::regex_search(body, std::regex(R"CEL(<b\b)CEL", std::regex::icase));
        std::smatch color;
        if (std::regex_search(body, color, std::regex(R"CEL(<color\b([^>]*)/?>)CEL", std::regex::icase))) {
            font.color = attr_value(color[1].str(), "rgb");
        }
        fonts.push_back(std::move(font));
    }
    if (fonts.empty()) fonts.push_back({});

    std::vector<std::string> fills;
    std::string fills_xml = xml_section(xml, "fills");
    std::regex fill_re(R"CEL(<fill\b[^>]*>([\s\S]*?)</fill>)CEL", std::regex::icase);
    for (auto it = std::sregex_iterator(fills_xml.begin(), fills_xml.end(), fill_re); it != std::sregex_iterator(); ++it) {
        std::string color;
        std::smatch match;
        std::string body = (*it)[1].str();
        if (std::regex_search(body, match, std::regex(R"CEL(<fgColor\b([^>]*)/?>)CEL", std::regex::icase))) {
            color = attr_value(match[1].str(), "rgb");
        }
        fills.push_back(color);
    }
    if (fills.empty()) fills.push_back("");

    std::vector<std::string> borders;
    std::string borders_xml = xml_section(xml, "borders");
    std::regex border_re(R"CEL(<border\b[^>]*>([\s\S]*?)</border>)CEL", std::regex::icase);
    for (auto it = std::sregex_iterator(borders_xml.begin(), borders_xml.end(), border_re); it != std::sregex_iterator(); ++it) {
        std::string body = (*it)[1].str();
        bool styled = std::regex_search(body, std::regex(R"CEL(<(?:left|right|top|bottom)\b[^>]*style\s*=)CEL", std::regex::icase));
        borders.push_back(styled ? "thin" : "");
    }
    if (borders.empty()) borders.push_back("");

    std::string xfs_xml = xml_section(xml, "cellXfs");
    std::regex xf_re(R"CEL(<xf\b([^>]*?)(?:/>|>([\s\S]*?)</xf>))CEL", std::regex::icase);
    std::vector<CellStyle> parsed;
    for (auto it = std::sregex_iterator(xfs_xml.begin(), xfs_xml.end(), xf_re); it != std::sregex_iterator(); ++it) {
        std::string attrs = (*it)[1].str();
        std::string body = (*it)[2].matched ? (*it)[2].str() : "";
        CellStyle style;
        int font_id = std::atoi(attr_value(attrs, "fontId").c_str());
        int fill_id = std::atoi(attr_value(attrs, "fillId").c_str());
        int border_id = std::atoi(attr_value(attrs, "borderId").c_str());
        int num_fmt_id = std::atoi(attr_value(attrs, "numFmtId").c_str());
        if (font_id >= 0 && font_id < static_cast<int>(fonts.size())) {
            style.bold = fonts[static_cast<size_t>(font_id)].bold;
            style.font_color = fonts[static_cast<size_t>(font_id)].color;
        }
        if (fill_id >= 0 && fill_id < static_cast<int>(fills.size())) style.background = fills[static_cast<size_t>(fill_id)];
        if (border_id >= 0 && border_id < static_cast<int>(borders.size())) style.border = borders[static_cast<size_t>(border_id)];
        auto format = number_formats.find(num_fmt_id);
        if (format != number_formats.end()) style.number_format = format->second;
        std::smatch alignment;
        if (std::regex_search(body, alignment, std::regex(R"CEL(<alignment\b([^>]*)/?>)CEL", std::regex::icase))) {
            style.horizontal_alignment = attr_value(alignment[1].str(), "horizontal");
            std::string wrap = attr_value(alignment[1].str(), "wrapText");
            style.wrap_text = wrap == "1" || uppercase(wrap) == "TRUE";
        }
        parsed.push_back(std::move(style));
    }
    return parsed.empty() ? styles : parsed;
}

std::string normalize_zip_target(const std::string& source, const std::string& target) {
    std::string combined;
    if (!target.empty() && target.front() == '/') combined = target.substr(1);
    else {
        size_t slash = source.find_last_of('/');
        combined = (slash == std::string::npos ? "" : source.substr(0, slash + 1)) + target;
    }
    std::vector<std::string> parts;
    std::stringstream stream(combined);
    std::string part;
    while (std::getline(stream, part, '/')) {
        if (part.empty() || part == ".") continue;
        if (part == "..") {
            if (parts.empty()) return "";
            parts.pop_back();
        } else {
            parts.push_back(part);
        }
    }
    std::string normalized;
    for (const auto& item : parts) {
        if (!normalized.empty()) normalized += '/';
        normalized += item;
    }
    return normalized;
}

void parse_tables_into(Sheet& sheet, const std::string& sheet_xml, const std::string& sheet_target,
                       const std::map<std::string, std::string>& entries) {
    size_t slash = sheet_target.find_last_of('/');
    std::string rel_path = (slash == std::string::npos ? "" : sheet_target.substr(0, slash + 1))
        + "_rels/" + (slash == std::string::npos ? sheet_target : sheet_target.substr(slash + 1)) + ".rels";
    auto rel_file = entries.find(rel_path);
    if (rel_file == entries.end()) return;

    std::map<std::string, std::string> table_targets;
    std::regex rel_re(R"CEL(<Relationship\b([^>]*)/?>)CEL", std::regex::icase);
    for (auto it = std::sregex_iterator(rel_file->second.begin(), rel_file->second.end(), rel_re); it != std::sregex_iterator(); ++it) {
        std::string attrs = (*it)[1].str();
        if (attr_value(attrs, "Type").find("/table") == std::string::npos) continue;
        table_targets[attr_value(attrs, "Id")] = normalize_zip_target(sheet_target, attr_value(attrs, "Target"));
    }

    std::regex part_re(R"CEL(<tablePart\b([^>]*)/?>)CEL", std::regex::icase);
    for (auto it = std::sregex_iterator(sheet_xml.begin(), sheet_xml.end(), part_re); it != std::sregex_iterator(); ++it) {
        auto target = table_targets.find(attr_value((*it)[1].str(), "r:id"));
        if (target == table_targets.end()) continue;
        auto table_file = entries.find(target->second);
        if (table_file == entries.end()) continue;
        std::smatch table_match;
        if (!std::regex_search(table_file->second, table_match, std::regex(R"CEL(<table\b([^>]*)>)CEL", std::regex::icase))) continue;
        auto range = parse_range(attr_value(table_match[1].str(), "ref"));
        std::string name = xml_unescape(attr_value(table_match[1].str(), "displayName"));
        if (name.empty()) name = xml_unescape(attr_value(table_match[1].str(), "name"));
        if (range && !name.empty()) sheet.tables.push_back(TableRef{name, *range});
    }
}

void parse_sheet_xml_into(Sheet& sheet, const std::string& xml, const std::vector<std::string>& shared_strings,
                          const std::vector<CellStyle>& styles) {
    std::regex col_re(R"CEL(<col\b([^>]*)/?>)CEL", std::regex::icase);
    for (auto it = std::sregex_iterator(xml.begin(), xml.end(), col_re); it != std::sregex_iterator(); ++it) {
        std::string attrs = (*it)[1].str();
        int first = std::atoi(attr_value(attrs, "min").c_str());
        int last = std::atoi(attr_value(attrs, "max").c_str());
        double width=0;if(!parse_decimal(attr_value(attrs,"width"),width))continue;
        if (first < 1 || last < first || last > XLSX_MAX_COLUMNS || width <= 0) continue;
        for (int col = first; col <= last; col++) sheet.column_widths[col] = width;
    }
    std::regex row_re(R"CEL(<row\b([^>]*)/?>)CEL", std::regex::icase);
    for (auto it = std::sregex_iterator(xml.begin(), xml.end(), row_re); it != std::sregex_iterator(); ++it) {
        std::string attrs = (*it)[1].str();
        int row = std::atoi(attr_value(attrs, "r").c_str());
        double height=0;if(!parse_decimal(attr_value(attrs,"ht"),height))continue;
        if (row >= 1 && row <= XLSX_MAX_ROWS && height > 0) sheet.row_heights[row] = height;
    }

    std::regex cell_re(R"CEL(<c\b([^>]*)>([\s\S]*?)</c>|<c\b([^>]*)/>)CEL", std::regex::icase);
    auto begin = std::sregex_iterator(xml.begin(), xml.end(), cell_re);
    auto end = std::sregex_iterator();
    for (auto it = begin; it != end; ++it) {
        std::string attrs = (*it)[1].matched ? (*it)[1].str() : (*it)[3].str();
        std::string addr = attr_value(attrs, "r");
        auto coord = parse_cell_address(addr);
        if (!coord) continue;
        std::string body = (*it)[2].matched ? (*it)[2].str() : "";
        CellValue value = make_blank();
        std::smatch match;
        std::string type = attr_value(attrs, "t");
        if (std::regex_search(body, match, std::regex(R"CEL(<f[^>]*>([\s\S]*?)</f>)CEL", std::regex::icase))) {
            value = make_formula("=" + xml_unescape(match[1].str()));
        } else if (type == "inlineStr" && std::regex_search(body, match, std::regex(R"CEL(<t[^>]*>([\s\S]*?)</t>)CEL", std::regex::icase))) {
            value = make_text(xml_unescape(match[1].str()));
        } else if (type == "s" && std::regex_search(body, match, std::regex(R"CEL(<v>([\s\S]*?)</v>)CEL", std::regex::icase))) {
            int index = std::atoi(match[1].str().c_str());
            value = index >= 0 && index < static_cast<int>(shared_strings.size()) ? make_text(shared_strings[static_cast<size_t>(index)]) : make_blank();
        } else if (type == "b" && std::regex_search(body, match, std::regex(R"CEL(<v>([\s\S]*?)</v>)CEL", std::regex::icase))) {
            value = make_bool(trim(match[1].str()) == "1");
        } else if ((type == "str" || type == "e") && std::regex_search(body, match, std::regex(R"CEL(<v>([\s\S]*?)</v>)CEL", std::regex::icase))) {
            value = make_text(xml_unescape(match[1].str()));
        } else if (std::regex_search(body, match, std::regex(R"CEL(<v>([\s\S]*?)</v>)CEL", std::regex::icase))) {
            value = parse_text_value(xml_unescape(match[1].str()));
        }
        Cell& cell = ensure_cell(sheet, coord->first, coord->second);
        cell.value = value;
        int style_id = std::atoi(attr_value(attrs, "s").c_str());
        if (style_id >= 0 && style_id < static_cast<int>(styles.size())) cell.style = styles[static_cast<size_t>(style_id)];
    }

    std::regex merge_re(R"CEL(<mergeCell\b([^>]*)/?>)CEL", std::regex::icase);
    auto merge_begin = std::sregex_iterator(xml.begin(), xml.end(), merge_re);
    for (auto it = merge_begin; it != end; ++it) {
        std::string ref = attr_value((*it)[1].str(), "ref");
        auto parsed = parse_range(ref);
        if (parsed) sheet.merged_ranges.push_back(*parsed);
    }

    std::regex filter_re(R"CEL(<autoFilter\b([^>]*)/?>)CEL", std::regex::icase);
    std::smatch filter_match;
    if (std::regex_search(xml, filter_match, filter_re)) {
        auto parsed = parse_range(attr_value(filter_match[1].str(), "ref"));
        if (parsed) sheet.auto_filter = *parsed;
    }
}

bool parse_workbook_from_entries(Workbook& workbook, const std::map<std::string, std::string>& entries) {
    auto workbook_xml_it = entries.find("xl/workbook.xml");
    if (workbook_xml_it == entries.end()) return fail("xlsxにworkbook.xmlがありません。");
    auto shared_strings = parse_shared_strings(entries);
    auto styles = parse_styles(entries);
    auto rels = parse_workbook_relationships(entries);
    workbook.recalculate_on_open = workbook_xml_it->second.find("fullCalcOnLoad=\"1\"") != std::string::npos;
    std::regex sheet_re(R"CEL(<sheet\b([^>]*)/?>)CEL", std::regex::icase);
    auto begin = std::sregex_iterator(workbook_xml_it->second.begin(), workbook_xml_it->second.end(), sheet_re);
    auto end = std::sregex_iterator();
    int index = 1;
    for (auto it = begin; it != end; ++it, ++index) {
        std::string attrs = (*it)[1].str();
        Sheet sheet;
        sheet.id = g_registry.next_sheet_id++;
        sheet.workbook_id = workbook.id;
        sheet.name = xml_unescape(attr_value(attrs, "name"));
        std::string rid = attr_value(attrs, "r:id");
        std::string target = rels.count(rid) ? rels[rid] : "xl/worksheets/sheet" + std::to_string(index) + ".xml";
        auto sheet_xml_it = entries.find(target);
        if (sheet_xml_it != entries.end()) {
            parse_sheet_xml_into(sheet, sheet_xml_it->second, shared_strings, styles);
            parse_tables_into(sheet, sheet_xml_it->second, target, entries);
        }
        workbook.sheets.push_back(std::move(sheet));
    }
    if (workbook.sheets.empty()) add_sheet(workbook.id, "Sheet1");
    return true;
}

} // namespace

Registry& registry() {
    return g_registry;
}

int new_workbook() {
    clear_error();
    Workbook workbook;
    workbook.id = g_registry.next_workbook_id++;
    g_registry.workbooks.push_back(std::move(workbook));
    return g_registry.workbooks.back().id;
}

int open_workbook(const std::string& path) {
    clear_error();
    std::map<std::string, std::string> entries;
    if (!read_zip(path, entries)) return 0;
    Workbook workbook;
    workbook.id = g_registry.next_workbook_id++;
    workbook.path = path;
    workbook.dirty = false;
    g_registry.workbooks.push_back(std::move(workbook));
    Workbook& created = g_registry.workbooks.back();
    if (!parse_workbook_from_entries(created, entries)) {
        g_registry.workbooks.pop_back();
        return 0;
    }
    return created.id;
}

bool save_workbook(int workbook_id) {
    Workbook* workbook = find_workbook(workbook_id);
    if (!workbook) return fail("ブックが見つかりません。");
    if (workbook->path.empty()) return fail("保存先が未設定です。別名保存を使ってください。");
    return save_workbook_as(workbook_id, workbook->path);
}

bool save_workbook_as(int workbook_id, const std::string& path) {
    clear_error();
    Workbook* workbook = find_workbook(workbook_id);
    if (!workbook) return fail("ブックが見つかりません。");
    if (edit_leases.count(workbook_id)) return fail("排他編集中は排他確定を使ってください。");
    if (path.empty()) return fail("保存先パスが空です。");
    auto entries = build_xlsx_entries(*workbook);
    if (!write_zip_atomic(path, std::move(entries))) return false;
    workbook->path = path;
    workbook->dirty = false;
    return true;
}

bool save_workbook_new(int id,const std::string& path){
    clear_error();
    auto* book=find_workbook(id);
    if(!book || path.empty() || edit_leases.count(id))return fail("ブック、保存先、または編集状態が不正です。");
    if(!write_zip_atomic(path,build_xlsx_entries(*book),false))return false;
    book->path=path;book->dirty=false;return true;
}

int open_workbook_locked(const std::string& path){
    clear_error();
    if(edit_leases.size()>=4 || path.empty()){fail("排他文書数/パスが不正です。");return 0;}
    std::error_code ec;auto target=std::filesystem::absolute(std::filesystem::u8path(path),ec);
    if(ec || !std::filesystem::is_regular_file(std::filesystem::symlink_status(target,ec)) || ec){
        fail("既存の通常ファイルを指定してください。");return 0;
    }
    auto lease=std::make_unique<detail::DocumentLease>(target);
    if(!lease->acquire() || !lease->read(lease->original)){fail("文書が編集中または読み取り不能です。");return 0;}
    auto normalized=target.u8string();
    int id=open_workbook(std::string(normalized.begin(),normalized.end()));if(!id)return 0;
    if(!lease->unchanged()){close_workbook(id);fail("読み込み中に元文書が変更されました。");return 0;}
    edit_leases.emplace(id,std::move(lease));return id;
}

bool commit_workbook_locked(int id){
    clear_error();auto it=edit_leases.find(id);auto* book=find_workbook(id);
    if(!book || it==edit_leases.end())return fail("排他編集ハンドルが必要です。");
    if(!write_zip_atomic(book->path,build_xlsx_entries(*book),true,it->second.get()))return false;
    // A successfully committed edit is terminal. No stale unlocked handle to the target remains.
    return close_workbook(id);
}

bool close_workbook(int workbook_id) {
    clear_error();
    edit_leases.erase(workbook_id);
    auto& workbooks = g_registry.workbooks;
    auto old_size = workbooks.size();
    workbooks.erase(std::remove_if(workbooks.begin(), workbooks.end(), [&](const Workbook& workbook) {
        return workbook.id == workbook_id;
    }), workbooks.end());
    if (workbooks.size() == old_size) return fail("ブックが見つかりません。");
    return true;
}

bool workbook_dirty(int workbook_id) {
    clear_error();
    Workbook* workbook = find_workbook(workbook_id);
    if (!workbook) {
        fail("ブックが見つかりません。");
        return false;
    }
    return workbook->dirty;
}

int add_sheet(int workbook_id, const std::string& name) {
    clear_error();
    Workbook* workbook = find_workbook(workbook_id);
    if (!workbook) {
        fail("ブックが見つかりません。");
        return 0;
    }
    std::string final_name = trim(name).empty() ? "Sheet" + std::to_string(workbook->sheets.size() + 1) : trim(name);
    if (!valid_sheet_name(final_name)) {
        fail("シート名が正しくありません。31文字以内で、[]:*?/\\を含めないでください: " + final_name);
        return 0;
    }
    for (const auto& sheet : workbook->sheets) {
        if (sheet.name == final_name) {
            fail("同じ名前のシートがすでにあります: " + final_name);
            return 0;
        }
    }
    Sheet sheet;
    sheet.id = g_registry.next_sheet_id++;
    sheet.workbook_id = workbook_id;
    sheet.name = final_name;
    workbook->sheets.push_back(std::move(sheet));
    workbook->dirty = true;
    return workbook->sheets.back().id;
}

int get_sheet(int workbook_id, const std::string& name) {
    clear_error();
    Workbook* workbook = find_workbook(workbook_id);
    if (!workbook) {
        fail("ブックが見つかりません。");
        return 0;
    }
    for (const auto& sheet : workbook->sheets) {
        if (sheet.name == name) return sheet.id;
    }
    fail("シートが見つかりません: " + name);
    return 0;
}

int get_sheet_by_index(int workbook_id, int one_based_index) {
    clear_error();
    Workbook* workbook = find_workbook(workbook_id);
    if (!workbook) {
        fail("ブックが見つかりません。");
        return 0;
    }
    if (one_based_index < 1 || one_based_index > static_cast<int>(workbook->sheets.size())) {
        fail("シート番号が範囲外です。");
        return 0;
    }
    return workbook->sheets[static_cast<size_t>(one_based_index - 1)].id;
}

bool delete_sheet(int workbook_id, const std::string& name) {
    clear_error();
    Workbook* workbook = find_workbook(workbook_id);
    if (!workbook) return fail("ブックが見つかりません。");
    if (workbook->sheets.size() <= 1) return fail("最後のシートは削除できません。");
    auto old_size = workbook->sheets.size();
    workbook->sheets.erase(std::remove_if(workbook->sheets.begin(), workbook->sheets.end(), [&](const Sheet& sheet) {
        return sheet.name == name;
    }), workbook->sheets.end());
    if (workbook->sheets.size() == old_size) return fail("シートが見つかりません: " + name);
    workbook->dirty = true;
    return true;
}

bool rename_sheet(int workbook_id, const std::string& old_name, const std::string& new_name) {
    clear_error();
    Workbook* workbook = find_workbook(workbook_id);
    if (!workbook) return fail("ブックが見つかりません。");
    std::string final_name = trim(new_name);
    if (!valid_sheet_name(final_name)) return fail("新しいシート名が正しくありません。31文字以内で、[]:*?/\\を含めないでください。");
    for (const auto& sheet : workbook->sheets) {
        if (sheet.name == final_name) return fail("同じ名前のシートがすでにあります: " + final_name);
    }
    for (auto& sheet : workbook->sheets) {
        if (sheet.name == old_name) {
            sheet.name = final_name;
            workbook->dirty = true;
            return true;
        }
    }
    return fail("シートが見つかりません: " + old_name);
}

int duplicate_sheet(int workbook_id, const std::string& source_name, const std::string& new_name) {
    clear_error();
    Workbook* workbook = find_workbook(workbook_id);
    if (!workbook) {
        fail("ブックが見つかりません。");
        return 0;
    }
    std::string final_name = trim(new_name);
    if (!valid_sheet_name(final_name)) {
        fail("新しいシート名が正しくありません。31文字以内で、[]:*?/\\を含めないでください。");
        return 0;
    }
    for (const auto& sheet : workbook->sheets) {
        if (sheet.name == final_name) {
            fail("同じ名前のシートがすでにあります: " + final_name);
            return 0;
        }
    }
    for (const auto& sheet : workbook->sheets) {
        if (sheet.name == source_name) {
            Sheet copy = sheet;
            copy.id = g_registry.next_sheet_id++;
            copy.name = final_name;
            copy.workbook_id = workbook_id;
            workbook->sheets.push_back(std::move(copy));
            workbook->dirty = true;
            return workbook->sheets.back().id;
        }
    }
    fail("シートが見つかりません: " + source_name);
    return 0;
}

std::vector<std::string> sheet_names(int workbook_id) {
    clear_error();
    Workbook* workbook = find_workbook(workbook_id);
    if (!workbook) {
        fail("ブックが見つかりません。");
        return {};
    }
    std::vector<std::string> names;
    for (const auto& sheet : workbook->sheets) names.push_back(sheet.name);
    return names;
}

std::string used_range(int sheet_id) {
    Sheet* sheet = find_sheet(sheet_id);
    if (!sheet || sheet->cells.empty()) return "A1:A1";
    int min_row = 1048576;
    int min_col = 16384;
    int max_row = 1;
    int max_col = 1;
    for (const auto& [coord, _] : sheet->cells) {
        min_row = std::min(min_row, coord.first);
        min_col = std::min(min_col, coord.second);
        max_row = std::max(max_row, coord.first);
        max_col = std::max(max_col, coord.second);
    }
    return cell_address(min_row, min_col) + ":" + cell_address(max_row, max_col);
}

bool set_cell(int sheet_id, const std::string& address, const CellValue& value) {
    clear_error();
    Sheet* sheet = find_sheet(sheet_id);
    if (!sheet) return fail("シートが見つかりません。");
    auto coord = parse_cell_address(address);
    if (!coord) return fail("セル番地が正しくありません: " + address);
    if (value.kind == CellKind::Number && !std::isfinite(value.number)) {
        return fail("セルには有限の数値だけを設定できます: " + address);
    }
    ensure_cell(*sheet, coord->first, coord->second).value = value;
    if (Workbook* workbook = workbook_for_sheet(sheet_id)) workbook->dirty = true;
    return true;
}

std::optional<CellValue> get_cell(int sheet_id, const std::string& address) {
    clear_error();
    Sheet* sheet = find_sheet(sheet_id);
    if (!sheet) {
        fail("シートが見つかりません。");
        return std::nullopt;
    }
    auto coord = parse_cell_address(address);
    if (!coord) {
        fail("セル番地が正しくありません: " + address);
        return std::nullopt;
    }
    auto found = sheet->cells.find(*coord);
    if (found == sheet->cells.end()) return make_blank();
    return found->second.value;
}

bool set_formula(int sheet_id, const std::string& address, const std::string& formula) {
    if (trim(formula).empty()) return fail("数式が空です: " + address);
    if (!set_cell(sheet_id, address, make_formula(formula))) return false;
    if (Workbook* workbook = workbook_for_sheet(sheet_id)) workbook->recalculate_on_open = true;
    return true;
}

bool clear_cell(int sheet_id, const std::string& address) {
    clear_error();
    Sheet* sheet = find_sheet(sheet_id);
    if (!sheet) return fail("シートが見つかりません。");
    auto coord = parse_cell_address(address);
    if (!coord) return fail("セル番地が正しくありません: " + address);
    sheet->cells.erase(*coord);
    if (Workbook* workbook = workbook_for_sheet(sheet_id)) workbook->dirty = true;
    return true;
}

std::string cell_type(int sheet_id, const std::string& address) {
    auto value = get_cell(sheet_id, address);
    if (!value) return "";
    switch (value->kind) {
        case CellKind::Number: return "数値";
        case CellKind::Boolean: return "真偽";
        case CellKind::Text: return "文字列";
        case CellKind::Formula: return "数式";
        default: return "空";
    }
}

std::vector<std::vector<CellValue>> get_range(int sheet_id, const std::string& range) {
    clear_error();
    std::vector<std::vector<CellValue>> rows;
    Sheet* sheet = find_sheet(sheet_id);
    if (!sheet) {
        fail("シートが見つかりません。");
        return rows;
    }
    auto parsed = parse_range(range);
    if (!parsed) {
        fail("範囲が正しくありません: " + range);
        return rows;
    }
    if (range_cell_count(*parsed) > MAX_OPERATION_CELLS) {
        fail("一度に取得できるセル数は1000万セルまでです。");
        return rows;
    }
    for (int row = parsed->start_row; row <= parsed->end_row; row++) {
        std::vector<CellValue> current;
        current.reserve(static_cast<size_t>(parsed->end_col - parsed->start_col + 1));
        for (int col = parsed->start_col; col <= parsed->end_col; col++) {
            auto found = sheet->cells.find({row, col});
            current.push_back(found == sheet->cells.end() ? make_blank() : found->second.value);
        }
        rows.push_back(std::move(current));
    }
    return rows;
}

bool set_range(int sheet_id, const std::string& start_address, const std::vector<std::vector<CellValue>>& values) {
    clear_error();
    Sheet* sheet = find_sheet(sheet_id);
    if (!sheet) return fail("シートが見つかりません。");
    auto start = parse_cell_address(start_address);
    if (!start) return fail("セル番地が正しくありません: " + start_address);
    size_t max_columns = 0;
    uint64_t cell_count = 0;
    for (const auto& row : values) {
        max_columns = std::max(max_columns, row.size());
        for (const auto& value : row)
            if (value.kind == CellKind::Number && !std::isfinite(value.number))
                return fail("範囲に有限でない数値が含まれています。");
        cell_count += row.size();
        if (cell_count > MAX_OPERATION_CELLS) return fail("一度に設定できるセル数は1000万セルまでです。");
    }
    if (values.size() > static_cast<size_t>(XLSX_MAX_ROWS - start->first + 1)
        || max_columns > static_cast<size_t>(XLSX_MAX_COLUMNS - start->second + 1)) {
        return fail("範囲設定がExcelの最大行数または最大列数を超えています。");
    }
    for (size_t r = 0; r < values.size(); r++) {
        for (size_t c = 0; c < values[r].size(); c++) {
            const CellValue& value = values[r][c];
            ensure_cell(*sheet, start->first + static_cast<int>(r), start->second + static_cast<int>(c)).value = value;
        }
    }
    if (Workbook* workbook = workbook_for_sheet(sheet_id)) workbook->dirty = true;
    return true;
}

bool append_rows(int sheet_id,int expected,const std::vector<std::vector<CellValue>>& rows){
    clear_error();auto* sheet=find_sheet(sheet_id);
    if(!sheet)return fail("シートがありません。");
    int last=sheet->cells.empty()?0:sheet->cells.rbegin()->first.first;
    if(expected!=last || rows.empty() || rows.size()>4096 || rows.size()>size_t(XLSX_MAX_ROWS-last))
        return fail("行末が変わったか、行数の上限を超えました。");
    size_t width=rows.front().size();
    if(!width || width>256 || rows.size()*width>65536 ||
       sheet->cells.size()>MAX_OPERATION_CELLS || rows.size()*width>MAX_OPERATION_CELLS-sheet->cells.size())return fail("追加セル数の上限です。");
    // Stage only the new reduced page. Existing worksheets and their cells are not copied.
    decltype(sheet->cells) pending;
    for(size_t r=0;r<rows.size();++r){
        if(rows[r].size()!=width)return fail("行の幅が一致しません。");
        for(size_t c=0;c<width;++c){
            const auto& v=rows[r][c];
            if(v.kind==CellKind::Formula || (v.kind==CellKind::Number&&!std::isfinite(v.number)))
                return fail("明示的な有限数値/文字列/真偽値/空セルが必要です。");
            pending.emplace(std::make_pair(last+1+int(r),1+int(c)),Cell{v,{}});
        }
    }
    sheet->cells.merge(pending);
    if(auto* book=workbook_for_sheet(sheet_id))book->dirty=true;
    return true;
}

bool copy_range(int sheet_id, const std::string& source_range, const std::string& target_start_address) {
    clear_error();
    auto rows = get_range(sheet_id, source_range);
    if (has_error()) return false;
    return set_range(sheet_id, target_start_address, rows);
}

bool clear_range(int sheet_id, const std::string& range) {
    clear_error();
    Sheet* sheet = find_sheet(sheet_id);
    if (!sheet) return fail("シートが見つかりません。");
    auto parsed = parse_range(range);
    if (!parsed) return fail("範囲が正しくありません: " + range);
    if (range_cell_count(*parsed) > MAX_OPERATION_CELLS) return fail("一度にクリアできるセル数は1000万セルまでです。");
    for (int row = parsed->start_row; row <= parsed->end_row; row++) {
        for (int col = parsed->start_col; col <= parsed->end_col; col++) sheet->cells.erase({row, col});
    }
    if (Workbook* workbook = workbook_for_sheet(sheet_id)) workbook->dirty = true;
    return true;
}

int range_row_count(const std::string& range) {
    clear_error();
    auto parsed = parse_range(range);
    if (!parsed) {
        fail("範囲が正しくありません: " + range);
        return 0;
    }
    return parsed->end_row - parsed->start_row + 1;
}

int range_column_count(const std::string& range) {
    clear_error();
    auto parsed = parse_range(range);
    if (!parsed) {
        fail("範囲が正しくありません: " + range);
        return 0;
    }
    return parsed->end_col - parsed->start_col + 1;
}

bool insert_row(int sheet_id, int row) {
    clear_error();
    if (row < 1 || row > XLSX_MAX_ROWS) return fail("行番号が正しくありません。");
    Sheet* sheet = find_sheet(sheet_id);
    if (!sheet) return fail("シートが見つかりません。");
    std::map<std::pair<int, int>, Cell> shifted;
    for (const auto& [coord, cell] : sheet->cells) {
        if (coord.first == XLSX_MAX_ROWS && coord.first >= row) return fail("行追加によりExcelの最大行数を超えます。");
        auto next = coord;
        if (next.first >= row) next.first++;
        shifted[next] = cell;
    }
    std::map<int, double> heights;
    for (const auto& [height_row, height] : sheet->row_heights) {
        if (height_row == XLSX_MAX_ROWS && height_row >= row) return fail("行追加によりExcelの最大行数を超えます。");
        heights[height_row >= row ? height_row + 1 : height_row] = height;
    }
    sheet->cells = std::move(shifted);
    sheet->row_heights = std::move(heights);
    update_ranges_for_insert_row(*sheet, row);
    if (Workbook* workbook = workbook_for_sheet(sheet_id)) workbook->dirty = true;
    return true;
}

bool delete_row(int sheet_id, int row) {
    clear_error();
    if (row < 1 || row > XLSX_MAX_ROWS) return fail("行番号が正しくありません。");
    Sheet* sheet = find_sheet(sheet_id);
    if (!sheet) return fail("シートが見つかりません。");
    std::map<std::pair<int, int>, Cell> shifted;
    for (const auto& [coord, cell] : sheet->cells) {
        if (coord.first == row) continue;
        auto next = coord;
        if (next.first > row) next.first--;
        shifted[next] = cell;
    }
    sheet->cells = std::move(shifted);
    std::map<int, double> heights;
    for (const auto& [height_row, height] : sheet->row_heights) {
        if (height_row == row) continue;
        heights[height_row > row ? height_row - 1 : height_row] = height;
    }
    sheet->row_heights = std::move(heights);
    update_ranges_for_delete_row(*sheet, row);
    if (Workbook* workbook = workbook_for_sheet(sheet_id)) workbook->dirty = true;
    return true;
}

bool insert_column(int sheet_id, const std::string& column) {
    clear_error();
    int col = column_number(column);
    if (col <= 0) return fail("列名が正しくありません: " + column);
    Sheet* sheet = find_sheet(sheet_id);
    if (!sheet) return fail("シートが見つかりません。");
    std::map<std::pair<int, int>, Cell> shifted;
    for (const auto& [coord, cell] : sheet->cells) {
        if (coord.second == XLSX_MAX_COLUMNS && coord.second >= col) return fail("列追加によりExcelの最大列数を超えます。");
        auto next = coord;
        if (next.second >= col) next.second++;
        shifted[next] = cell;
    }
    std::map<int, double> widths;
    for (const auto& [width_col, width] : sheet->column_widths) {
        if (width_col == XLSX_MAX_COLUMNS && width_col >= col) return fail("列追加によりExcelの最大列数を超えます。");
        widths[width_col >= col ? width_col + 1 : width_col] = width;
    }
    sheet->cells = std::move(shifted);
    sheet->column_widths = std::move(widths);
    update_ranges_for_insert_col(*sheet, col);
    if (Workbook* workbook = workbook_for_sheet(sheet_id)) workbook->dirty = true;
    return true;
}

bool delete_column(int sheet_id, const std::string& column) {
    clear_error();
    int col = column_number(column);
    if (col <= 0) return fail("列名が正しくありません: " + column);
    Sheet* sheet = find_sheet(sheet_id);
    if (!sheet) return fail("シートが見つかりません。");
    std::map<std::pair<int, int>, Cell> shifted;
    for (const auto& [coord, cell] : sheet->cells) {
        if (coord.second == col) continue;
        auto next = coord;
        if (next.second > col) next.second--;
        shifted[next] = cell;
    }
    std::map<int, double> widths;
    for (const auto& [width_col, width] : sheet->column_widths) {
        if (width_col == col) continue;
        widths[width_col > col ? width_col - 1 : width_col] = width;
    }
    sheet->cells = std::move(shifted);
    sheet->column_widths = std::move(widths);
    update_ranges_for_delete_col(*sheet, col);
    if (Workbook* workbook = workbook_for_sheet(sheet_id)) workbook->dirty = true;
    return true;
}

bool set_range_bold(int sheet_id, const std::string& range, bool bold) {
    return apply_style_range(sheet_id, range, [&](CellStyle& style) { style.bold = bold; });
}

bool set_range_font_color(int sheet_id, const std::string& range, const std::string& color) {
    if (!trim(color).empty() && normalize_color(color).empty()) return fail("文字色は#RRGGBBまたは#AARRGGBB形式で指定してください。");
    return apply_style_range(sheet_id, range, [&](CellStyle& style) { style.font_color = color; });
}

bool set_range_background(int sheet_id, const std::string& range, const std::string& color) {
    if (!trim(color).empty() && normalize_color(color).empty()) return fail("背景色は#RRGGBBまたは#AARRGGBB形式で指定してください。");
    return apply_style_range(sheet_id, range, [&](CellStyle& style) { style.background = color; });
}

bool set_range_number_format(int sheet_id, const std::string& range, const std::string& format) {
    return apply_style_range(sheet_id, range, [&](CellStyle& style) { style.number_format = format; });
}

bool set_range_border(int sheet_id, const std::string& range, const std::string& style) {
    std::string normalized = uppercase(trim(style));
    if (normalized == "なし" || normalized == "NONE" || normalized == "FALSE" || normalized == "0") normalized.clear();
    if (!normalized.empty()) normalized = "thin";
    return apply_style_range(sheet_id, range, [&](CellStyle& cell_style) { cell_style.border = normalized; });
}

bool set_range_centered(int sheet_id, const std::string& range) {
    return apply_style_range(sheet_id, range, [&](CellStyle& style) { style.horizontal_alignment = "center"; });
}

bool set_range_wrap(int sheet_id, const std::string& range, bool wrap) {
    return apply_style_range(sheet_id, range, [&](CellStyle& style) { style.wrap_text = wrap; });
}

bool set_column_width(int sheet_id, const std::string& column, double width) {
    clear_error();
    Sheet* sheet = find_sheet(sheet_id);
    if (!sheet) return fail("シートが見つかりません。");
    int col = column_number(column);
    if (col <= 0 || !std::isfinite(width) || width <= 0 || width > 255) return fail("列幅は0より大きく255以下で指定してください。");
    sheet->column_widths[col] = width;
    if (Workbook* workbook = workbook_for_sheet(sheet_id)) workbook->dirty = true;
    return true;
}

bool set_row_height(int sheet_id, int row, double height) {
    clear_error();
    Sheet* sheet = find_sheet(sheet_id);
    if (!sheet) return fail("シートが見つかりません。");
    if (row < 1 || row > XLSX_MAX_ROWS || !std::isfinite(height) || height <= 0 || height > 409) {
        return fail("行番号または行の高さが正しくありません。高さは0より大きく409以下で指定してください。");
    }
    sheet->row_heights[row] = height;
    if (Workbook* workbook = workbook_for_sheet(sheet_id)) workbook->dirty = true;
    return true;
}

bool auto_width(int sheet_id, const std::string& range) {
    clear_error();
    Sheet* sheet = find_sheet(sheet_id);
    if (!sheet) return fail("シートが見つかりません。");
    auto parsed = parse_range(range.empty() ? used_range(sheet_id) : range);
    auto column_range = parsed ? std::optional<std::pair<int, int>>({parsed->start_col, parsed->end_col}) : parse_column_range(range);
    if (!column_range) return fail("範囲が正しくありません: " + range);
    for (int col = column_range->first; col <= column_range->second; col++) {
        size_t max_len = 0;
        for (const auto& [coord, cell] : sheet->cells) {
            if (coord.second != col) continue;
            if (parsed && (coord.first < parsed->start_row || coord.first > parsed->end_row)) continue;
            max_len = std::max(max_len, cell_value_to_string(cell.value).size());
        }
        double width = std::clamp(static_cast<double>(max_len) * 1.2 + 2.0, 8.0, 60.0);
        sheet->column_widths[col] = width;
    }
    if (Workbook* workbook = workbook_for_sheet(sheet_id)) workbook->dirty = true;
    return true;
}

bool merge_range(int sheet_id, const std::string& range) {
    clear_error();
    Sheet* sheet = find_sheet(sheet_id);
    if (!sheet) return fail("シートが見つかりません。");
    auto parsed = parse_range(range);
    if (!parsed) return fail("範囲が正しくありません: " + range);
    if (parsed->start_row == parsed->end_row && parsed->start_col == parsed->end_col) {
        return fail("セル結合には2つ以上のセルが必要です。");
    }
    for (const auto& existing : sheet->merged_ranges) {
        if (same_range(existing, *parsed)) return true;
        if (ranges_overlap(existing, *parsed)) return fail("既存のセル結合範囲と重なっています: " + range);
    }
    sheet->merged_ranges.push_back(*parsed);
    if (Workbook* workbook = workbook_for_sheet(sheet_id)) workbook->dirty = true;
    return true;
}

bool unmerge_range(int sheet_id, const std::string& range) {
    clear_error();
    Sheet* sheet = find_sheet(sheet_id);
    if (!sheet) return fail("シートが見つかりません。");
    auto parsed = parse_range(range);
    if (!parsed) return fail("範囲が正しくありません: " + range);
    auto old_size = sheet->merged_ranges.size();
    sheet->merged_ranges.erase(std::remove_if(sheet->merged_ranges.begin(), sheet->merged_ranges.end(), [&](const RangeRef& existing) {
        return same_range(existing, *parsed);
    }), sheet->merged_ranges.end());
    if (sheet->merged_ranges.size() == old_size) return fail("解除する結合範囲が見つかりません: " + range);
    if (Workbook* workbook = workbook_for_sheet(sheet_id)) workbook->dirty = true;
    return true;
}

bool set_filter(int sheet_id, const std::string& range) {
    clear_error();
    Sheet* sheet = find_sheet(sheet_id);
    if (!sheet) return fail("シートが見つかりません。");
    auto parsed = parse_range(range);
    if (!parsed) return fail("範囲が正しくありません: " + range);
    sheet->auto_filter = *parsed;
    if (Workbook* workbook = workbook_for_sheet(sheet_id)) workbook->dirty = true;
    return true;
}

bool clear_filter(int sheet_id) {
    clear_error();
    Sheet* sheet = find_sheet(sheet_id);
    if (!sheet) return fail("シートが見つかりません。");
    sheet->auto_filter.reset();
    if (Workbook* workbook = workbook_for_sheet(sheet_id)) workbook->dirty = true;
    return true;
}

bool sort_range(int sheet_id, const std::string& range, const std::string& column, bool ascending) {
    clear_error();
    Sheet* sheet = find_sheet(sheet_id);
    if (!sheet) return fail("シートが見つかりません。");
    auto parsed = parse_range(range);
    if (!parsed) return fail("範囲が正しくありません: " + range);
    if (range_cell_count(*parsed) > MAX_OPERATION_CELLS) return fail("一度に並べ替えできるセル数は1000万セルまでです。");
    if (parsed->end_row <= parsed->start_row) return true;

    int sort_col = 0;
    std::string column_text = trim(column);
    if (!column_text.empty() && std::all_of(column_text.begin(), column_text.end(), [](unsigned char ch) { return std::isdigit(ch); })) {
        sort_col = parsed->start_col + std::atoi(column_text.c_str()) - 1;
    } else {
        sort_col = column_number(column_text);
    }
    if (sort_col < parsed->start_col || sort_col > parsed->end_col) {
        return fail("並べ替え列が範囲外です: " + column);
    }

    struct RowSnapshot {
        std::vector<std::optional<Cell>> cells;
        CellValue key;
    };
    std::vector<RowSnapshot> rows;
    int sort_index = sort_col - parsed->start_col;
    for (int row = parsed->start_row + 1; row <= parsed->end_row; row++) {
        RowSnapshot snapshot;
        for (int col = parsed->start_col; col <= parsed->end_col; col++) {
            auto found = sheet->cells.find({row, col});
            snapshot.cells.push_back(found == sheet->cells.end() ? std::optional<Cell>() : found->second);
        }
        if (sort_index >= 0 && sort_index < static_cast<int>(snapshot.cells.size()) && snapshot.cells[static_cast<size_t>(sort_index)]) {
            snapshot.key = snapshot.cells[static_cast<size_t>(sort_index)]->value;
        }
        rows.push_back(std::move(snapshot));
    }

    auto to_number = [](const CellValue& value, double& out) {
        if (value.kind == CellKind::Number) {
            out = value.number;
            return true;
        }
        std::string text = cell_value_to_string(value);
        return parse_decimal(trim(text),out);
    };
    auto less_row = [&](const RowSnapshot& left, const RowSnapshot& right) {
        double left_number = 0;
        double right_number = 0;
        bool left_is_number = to_number(left.key, left_number);
        bool right_is_number = to_number(right.key, right_number);
        if (left_is_number && right_is_number) {
            if (left_number == right_number) return false;
            return ascending ? left_number < right_number : left_number > right_number;
        }
        std::string left_text = cell_value_to_string(left.key);
        std::string right_text = cell_value_to_string(right.key);
        if (left_text == right_text) return false;
        return ascending ? left_text < right_text : left_text > right_text;
    };
    std::stable_sort(rows.begin(), rows.end(), less_row);

    for (int row = parsed->start_row + 1; row <= parsed->end_row; row++) {
        for (int col = parsed->start_col; col <= parsed->end_col; col++) sheet->cells.erase({row, col});
    }
    for (size_t r = 0; r < rows.size(); r++) {
        int row = parsed->start_row + 1 + static_cast<int>(r);
        for (size_t c = 0; c < rows[r].cells.size(); c++) {
            int col = parsed->start_col + static_cast<int>(c);
            if (rows[r].cells[c]) sheet->cells[{row, col}] = *rows[r].cells[c];
        }
    }
    if (Workbook* workbook = workbook_for_sheet(sheet_id)) workbook->dirty = true;
    return true;
}

bool remove_duplicates(int sheet_id, const std::string& range, const std::vector<int>& one_based_columns) {
    clear_error();
    Sheet* sheet = find_sheet(sheet_id);
    if (!sheet) return fail("シートが見つかりません。");
    auto parsed = parse_range(range);
    if (!parsed) return fail("範囲が正しくありません: " + range);
    if (range_cell_count(*parsed) > MAX_OPERATION_CELLS) return fail("一度に重複削除できるセル数は1000万セルまでです。");
    if (parsed->end_row <= parsed->start_row) return true;

    int column_count = parsed->end_col - parsed->start_col + 1;
    std::vector<int> columns = one_based_columns;
    if (columns.empty()) {
        for (int column = 1; column <= column_count; column++) columns.push_back(column);
    }
    std::sort(columns.begin(), columns.end());
    columns.erase(std::unique(columns.begin(), columns.end()), columns.end());
    if (std::any_of(columns.begin(), columns.end(), [&](int column) { return column < 1 || column > column_count; })) {
        return fail("重複判定に使う列番号が範囲外です。");
    }

    auto key_part = [](const CellValue& value) {
        std::string text = cell_value_to_string(value);
        return std::to_string(static_cast<int>(value.kind)) + ":" + std::to_string(text.size()) + ":" + text;
    };
    using Snapshot = std::vector<std::optional<Cell>>;
    std::set<std::string> seen;
    std::vector<Snapshot> kept;
    for (int row = parsed->start_row + 1; row <= parsed->end_row; row++) {
        Snapshot snapshot;
        std::string key;
        for (int col = parsed->start_col; col <= parsed->end_col; col++) {
            auto found = sheet->cells.find({row, col});
            snapshot.push_back(found == sheet->cells.end() ? std::optional<Cell>() : found->second);
        }
        for (int column : columns) {
            const auto& cell = snapshot[static_cast<size_t>(column - 1)];
            std::string part = cell ? key_part(cell->value) : key_part(make_blank());
            key += std::to_string(part.size()) + ":" + part;
        }
        if (seen.insert(key).second) kept.push_back(std::move(snapshot));
    }

    for (int row = parsed->start_row + 1; row <= parsed->end_row; row++) {
        for (int col = parsed->start_col; col <= parsed->end_col; col++) sheet->cells.erase({row, col});
    }
    for (size_t row_index = 0; row_index < kept.size(); row_index++) {
        int row = parsed->start_row + 1 + static_cast<int>(row_index);
        for (size_t col_index = 0; col_index < kept[row_index].size(); col_index++) {
            if (kept[row_index][col_index]) {
                sheet->cells[{row, parsed->start_col + static_cast<int>(col_index)}] = *kept[row_index][col_index];
            }
        }
    }

    int removed = (parsed->end_row - parsed->start_row) - static_cast<int>(kept.size());
    if (removed > 0) {
        if (sheet->auto_filter && same_range(*sheet->auto_filter, *parsed)) sheet->auto_filter->end_row -= removed;
        for (auto& table : sheet->tables) {
            if (same_range(table.range, *parsed)) table.range.end_row -= removed;
        }
        if (Workbook* workbook = workbook_for_sheet(sheet_id)) workbook->dirty = true;
    }
    return true;
}

bool make_table(int sheet_id, const std::string& range, const std::string& name) {
    clear_error();
    Sheet* sheet = find_sheet(sheet_id);
    if (!sheet) return fail("シートが見つかりません。");
    auto parsed = parse_range(range);
    if (!parsed) return fail("範囲が正しくありません: " + range);
    std::string final_name = trim(name).empty() ? "Table" + std::to_string(sheet->tables.size() + 1) : trim(name);
    if (!valid_table_name(final_name)) return fail("表の名前が正しくありません。空白や記号を避け、数字以外から始めてください: " + final_name);
    if (parsed->end_row <= parsed->start_row) return fail("表には見出し行と1行以上のデータが必要です。");
    Workbook* workbook = workbook_for_sheet(sheet_id);
    if (!workbook) return fail("ブックが見つかりません。");
    for (const auto& current_sheet : workbook->sheets) {
        for (const auto& table : current_sheet.tables) {
            if (table.name == final_name) return fail("同じ名前の表がすでにあります: " + final_name);
            if (current_sheet.id == sheet_id && ranges_overlap(table.range, *parsed)) {
                return fail("既存の表と範囲が重なっています: " + range);
            }
        }
    }
    sheet->tables.push_back(TableRef{final_name, *parsed});

    std::string header = cell_address(parsed->start_row, parsed->start_col) + ":" + cell_address(parsed->start_row, parsed->end_col);
    if (!set_range_bold(sheet_id, header, true)) return false;
    if (!set_range_font_color(sheet_id, header, "#FFFFFF")) return false;
    if (!set_range_background(sheet_id, header, "#2563EB")) return false;
    if (!set_range_centered(sheet_id, header)) return false;
    if (!set_range_border(sheet_id, range, "thin")) return false;
    if (!set_filter(sheet_id, range)) return false;
    workbook->dirty = true;
    return true;
}

bool request_recalculation(int workbook_id) {
    clear_error();
    Workbook* workbook = find_workbook(workbook_id);
    if (!workbook) return fail("ブックが見つかりません。");
    workbook->recalculate_on_open = true;
    workbook->dirty = true;
    return true;
}

std::vector<std::vector<CellValue>> read_csv(const std::string& path) {
    clear_error();
    std::error_code size_error;
    uintmax_t csv_size = std::filesystem::file_size(path, size_error);
    if (!size_error && csv_size > MAX_ARCHIVE_SIZE) {
        fail("CSVが大きすぎます。安全上の上限は256MBです。");
        return {};
    }
    std::ifstream in(path, std::ios::binary);
    std::vector<std::vector<CellValue>> rows;
    if (!in) {
        fail("CSVを開けません: " + path);
        return rows;
    }
    char bom[3]{};
    in.read(bom, sizeof(bom));
    if (in.gcount() != 3 || std::string(bom, 3) != "\xEF\xBB\xBF") {
        in.clear();
        in.seekg(0);
        if (!in) { fail("CSVを読み戻せません。"); return {}; }
    }
    std::vector<std::vector<std::string>> raw_rows;
    if (!parse_csv_stream(in, raw_rows)) return rows;
    if (raw_rows.size() > static_cast<size_t>(XLSX_MAX_ROWS)) {
        fail("CSVの行数がExcelの最大行数を超えています。");
        return {};
    }
    for (const auto& raw : raw_rows) {
        if (raw.size() > static_cast<size_t>(XLSX_MAX_COLUMNS)) {
            fail("CSVの列数がExcelの最大列数を超えています。");
            return {};
        }
        std::vector<CellValue> row;
        for (const auto& cell : raw) row.push_back(parse_csv_value(cell));
        rows.push_back(std::move(row));
    }
    return rows;
}

bool write_csv_impl(const std::string& path, const std::vector<std::vector<CellValue>>& rows,bool spreadsheet) {
    clear_error();
    namespace fs=std::filesystem;
    try{
        fs::path target(std::u8string(path.begin(),path.end()));
        auto parent=target.has_parent_path()?target.parent_path():fs::path(".");
        std::error_code ec;
        auto state=fs::symlink_status(target,ec);
        if(ec&&ec!=std::errc::no_such_file_or_directory)return fail("CSV保存先を確認できません");
        if(fs::exists(state)&&!fs::is_regular_file(state))return fail("CSV保存先は通常ファイルにしてください");
        detail::StagedOutput out(parent);
        if(rows.size()>static_cast<size_t>(XLSX_MAX_ROWS))return fail("CSV行数上限です");
        size_t bytes=0,cells=0;
        auto append=[&](const std::string& part){
            if(part.size()>MAX_ARCHIVE_SIZE-bytes)throw std::runtime_error("CSVのサイズ上限です");
            out.write(part.data(),static_cast<std::streamsize>(part.size()));bytes+=part.size();
        };
        for(size_t r=0;r<rows.size();++r){
            if(rows[r].size()>static_cast<size_t>(XLSX_MAX_COLUMNS)||rows[r].size()>MAX_OPERATION_CELLS-cells)return fail("CSVのセル数または列数上限です");
            cells+=rows[r].size();
            for(size_t c=0;c<rows[r].size();++c){
                if(c)append(",");
                const auto& value=rows[r][c];
                if(value.kind==CellKind::Number&&!std::isfinite(value.number))return fail("有限の数値が必要です");
                if(value.text.size()>16*1024*1024||value.text.find('\0')!=std::string::npos)return fail("CSVのセルサイズまたはNULが不正です");
                append(csv_escape(csv_output_value(value,spreadsheet)));
            }
            if(r+1<rows.size())append("\n");
        }
        if(!out||!out.publish(target))return fail("CSV保存失敗。既存ファイルは変更していません");
        return true;
    }catch(const std::exception& e){return fail(e.what());}
}
bool write_csv(const std::string& path,const std::vector<std::vector<CellValue>>& rows){
    return write_csv_impl(path,rows,false);
}
bool write_csv_spreadsheet(const std::string& path,const std::vector<std::vector<CellValue>>& rows){
    return write_csv_impl(path,rows,true);
}
bool csv_to_sheet(int sheet_id, const std::string& path, const std::string& start_address) {
    auto rows = read_csv(path);
    if (has_error()) return false;
    return set_range(sheet_id, start_address, rows);
}

bool range_to_csv(int sheet_id, const std::string& range, const std::string& path) {
    auto rows = get_range(sheet_id, range);
    if (has_error()) return false;
    return write_csv(path, rows);
}

bool range_to_csv_spreadsheet(int sheet_id,const std::string& range,const std::string& path){
    auto rows=get_range(sheet_id,range);if(has_error())return false;return write_csv_spreadsheet(path,rows);
}

std::string sum_formula(const std::string& range) {
    clear_error();
    if (!parse_range(range)) {
        fail("範囲が正しくありません: " + range);
        return "";
    }
    return "=SUM(" + range + ")";
}

std::string average_formula(const std::string& range) {
    clear_error();
    if (!parse_range(range)) {
        fail("範囲が正しくありません: " + range);
        return "";
    }
    return "=AVERAGE(" + range + ")";
}

std::string count_formula(const std::string& range) {
    clear_error();
    if (!parse_range(range)) {
        fail("範囲が正しくありません: " + range);
        return "";
    }
    return "=COUNT(" + range + ")";
}

std::string conditional_sum_formula(const std::string& sum_range, const std::string& condition_range, const std::string& condition) {
    clear_error();
    if (!parse_range(sum_range) || !parse_range(condition_range)) {
        fail("条件合計式の範囲が正しくありません。");
        return "";
    }
    std::string escaped = condition;
    size_t pos = 0;
    while ((pos = escaped.find('"', pos)) != std::string::npos) {
        escaped.insert(pos, 1, '"');
        pos += 2;
    }
    return "=SUMIF(" + condition_range + ",\"" + escaped + "\"," + sum_range + ")";
}

int64_t days_from_civil(int year, unsigned month, unsigned day) {
    year -= month <= 2;
    const int era = (year >= 0 ? year : year - 399) / 400;
    const unsigned year_of_era = static_cast<unsigned>(year - era * 400);
    const unsigned day_of_year = (153 * (month + (month > 2 ? -3 : 9)) + 2) / 5 + day - 1;
    const unsigned day_of_era = year_of_era * 365 + year_of_era / 4 - year_of_era / 100 + day_of_year;
    return static_cast<int64_t>(era) * 146097 + static_cast<int64_t>(day_of_era) - 719468;
}

std::tuple<int, unsigned, unsigned> civil_from_days(int64_t days) {
    days += 719468;
    const int64_t era = (days >= 0 ? days : days - 146096) / 146097;
    const unsigned day_of_era = static_cast<unsigned>(days - era * 146097);
    const unsigned year_of_era = (day_of_era - day_of_era / 1460 + day_of_era / 36524 - day_of_era / 146096) / 365;
    int year = static_cast<int>(year_of_era) + static_cast<int>(era) * 400;
    const unsigned day_of_year = day_of_era - (365 * year_of_era + year_of_era / 4 - year_of_era / 100);
    const unsigned month_prime = (5 * day_of_year + 2) / 153;
    const unsigned day = day_of_year - (153 * month_prime + 2) / 5 + 1;
    const unsigned month = month_prime + (month_prime < 10 ? 3 : -9);
    year += month <= 2;
    return {year, month, day};
}

bool valid_date(int year, int month, int day) {
    if (year < 1900 || year > 9999 || month < 1 || month > 12 || day < 1) return false;
    static constexpr int month_days[] = {31, 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31};
    int limit = month_days[month - 1];
    bool leap = year % 4 == 0 && (year % 100 != 0 || year % 400 == 0);
    if (month == 2 && leap) limit++;
    return day <= limit;
}

double date_serial(const std::string& iso_date) {
    clear_error();
    std::smatch match;
    std::string date = trim(iso_date);
    if (!std::regex_match(date, match, std::regex(R"((\d{4})-(\d{2})-(\d{2}))"))) {
        fail("日付はYYYY-MM-DD形式で指定してください: " + iso_date);
        return 0;
    }
    int year = std::atoi(match[1].str().c_str());
    int month = std::atoi(match[2].str().c_str());
    int day = std::atoi(match[3].str().c_str());
    if (!valid_date(year, month, day)) {
        fail("日付が正しくありません: " + iso_date);
        return 0;
    }
    int64_t days = days_from_civil(year, static_cast<unsigned>(month), static_cast<unsigned>(day));
    int64_t base = days_from_civil(1899, 12, 31);
    int64_t serial = days - base;
    if (days >= days_from_civil(1900, 3, 1)) serial++;
    return static_cast<double>(serial);
}

std::string date_from_serial(double serial) {
    clear_error();
    if (!std::isfinite(serial) || serial < 1 || serial > 2958465 || std::floor(serial) != serial) {
        fail("日付シリアルは1から2958465までの整数で指定してください。");
        return "";
    }
    int64_t whole = static_cast<int64_t>(serial);
    if (whole == 60) return "1900-02-29";
    if (whole > 60) whole--;
    auto [year, month, day] = civil_from_days(days_from_civil(1899, 12, 31) + whole);
    std::ostringstream out;
    out.imbue(std::locale::classic());
    out << std::setfill('0') << std::setw(4) << year << '-' << std::setw(2) << month << '-' << std::setw(2) << day;
    return out.str();
}

std::string last_error() {
    return g_registry.last_error;
}

bool has_error() {
    return !g_registry.last_error.empty();
}

void clear_error() {
    g_registry.last_error.clear();
}

CellValue make_text(std::string value) {
    CellValue cell;
    cell.kind = CellKind::Text;
    cell.text = std::move(value);
    return cell;
}

CellValue make_number(double value) {
    CellValue cell;
    cell.kind = CellKind::Number;
    cell.number = value;
    return cell;
}

CellValue make_bool(bool value) {
    CellValue cell;
    cell.kind = CellKind::Boolean;
    cell.boolean = value;
    return cell;
}

CellValue make_formula(std::string value) {
    CellValue cell;
    cell.kind = CellKind::Formula;
    cell.text = std::move(value);
    return cell;
}

CellValue make_blank() {
    return {};
}

std::string cell_value_to_string(const CellValue& value) {
    switch (value.kind) {
        case CellKind::Number: return number_to_string(value.number);
        case CellKind::Boolean: return value.boolean ? "真" : "偽";
        case CellKind::Formula: return value.text;
        case CellKind::Text: return value.text;
        default: return "";
    }
}

std::optional<std::pair<int, int>> parse_cell_address(const std::string& address) {
    std::string text = uppercase(trim(address));
    int col = 0;
    size_t pos = 0;
    while (pos < text.size() && text[pos] >= 'A' && text[pos] <= 'Z') {
        int digit = text[pos] - 'A' + 1;
        if (col > (XLSX_MAX_COLUMNS - digit) / 26) return std::nullopt;
        col = col * 26 + digit;
        pos++;
    }
    if (col <= 0 || col > XLSX_MAX_COLUMNS || pos >= text.size()) return std::nullopt;
    int row = 0;
    while (pos < text.size() && std::isdigit(static_cast<unsigned char>(text[pos]))) {
        int digit = text[pos] - '0';
        if (row > (XLSX_MAX_ROWS - digit) / 10) return std::nullopt;
        row = row * 10 + digit;
        pos++;
    }
    if (pos != text.size() || row <= 0 || row > XLSX_MAX_ROWS) return std::nullopt;
    return std::pair<int, int>{row, col};
}

std::optional<RangeRef> parse_range(const std::string& range) {
    std::string text = trim(range);
    auto colon = text.find(':');
    if (colon == std::string::npos) {
        auto cell = parse_cell_address(text);
        if (!cell) return std::nullopt;
        return RangeRef{cell->first, cell->second, cell->first, cell->second};
    }
    auto left = parse_cell_address(text.substr(0, colon));
    auto right = parse_cell_address(text.substr(colon + 1));
    if (!left || !right) return std::nullopt;
    return RangeRef{
        std::min(left->first, right->first),
        std::min(left->second, right->second),
        std::max(left->first, right->first),
        std::max(left->second, right->second)
    };
}

std::string cell_address(int row, int col) {
    if (row < 1 || row > XLSX_MAX_ROWS || col < 1 || col > XLSX_MAX_COLUMNS) return "";
    std::string letters;
    int value = col;
    while (value > 0) {
        value--;
        letters.insert(letters.begin(), static_cast<char>('A' + (value % 26)));
        value /= 26;
    }
    return letters + std::to_string(row);
}

} // namespace jp_cel
