#pragma once

#include <map>
#include <optional>
#include <string>
#include <utility>
#include <vector>

namespace jp_cel {

enum class CellKind {
    Blank,
    Number,
    Boolean,
    Text,
    Formula
};

struct CellValue {
    CellKind kind = CellKind::Blank;
    double number = 0.0;
    bool boolean = false;
    std::string text;
};

struct CellStyle {
    bool bold = false;
    bool wrap_text = false;
    std::string background;
    std::string font_color;
    std::string number_format;
    std::string border;
    std::string horizontal_alignment;
};

struct Cell {
    CellValue value;
    CellStyle style;
};

struct RangeRef {
    int start_row = 1;
    int start_col = 1;
    int end_row = 1;
    int end_col = 1;
};

struct TableRef {
    std::string name;
    RangeRef range;
};

struct Sheet {
    int id = 0;
    int workbook_id = 0;
    std::string name;
    std::map<std::pair<int, int>, Cell> cells;
    std::map<int, double> column_widths;
    std::map<int, double> row_heights;
    std::vector<RangeRef> merged_ranges;
    std::optional<RangeRef> auto_filter;
    std::vector<TableRef> tables;
};

struct Workbook {
    int id = 0;
    std::string path;
    bool dirty = false;
    bool recalculate_on_open = false;
    std::vector<Sheet> sheets;
};

struct Registry {
    int next_workbook_id = 1;
    int next_sheet_id = 1;
    std::vector<Workbook> workbooks;
    std::string last_error;
};

Registry& registry();

int new_workbook();
int open_workbook(const std::string& path);
bool save_workbook(int workbook_id);
bool save_workbook_as(int workbook_id, const std::string& path);
bool save_workbook_new(int id,const std::string& path);
int open_workbook_locked(const std::string& path);
bool commit_workbook_locked(int id);
bool append_rows(int sheet_id,int expected,const std::vector<std::vector<CellValue>>& rows);
bool close_workbook(int workbook_id);
bool workbook_dirty(int workbook_id);

int add_sheet(int workbook_id, const std::string& name);
int get_sheet(int workbook_id, const std::string& name);
int get_sheet_by_index(int workbook_id, int one_based_index);
bool delete_sheet(int workbook_id, const std::string& name);
bool rename_sheet(int workbook_id, const std::string& old_name, const std::string& new_name);
int duplicate_sheet(int workbook_id, const std::string& source_name, const std::string& new_name);
std::vector<std::string> sheet_names(int workbook_id);
std::string used_range(int sheet_id);

bool set_cell(int sheet_id, const std::string& address, const CellValue& value);
std::optional<CellValue> get_cell(int sheet_id, const std::string& address);
bool set_formula(int sheet_id, const std::string& address, const std::string& formula);
bool clear_cell(int sheet_id, const std::string& address);
std::string cell_type(int sheet_id, const std::string& address);

std::vector<std::vector<CellValue>> get_range(int sheet_id, const std::string& range);
bool set_range(int sheet_id, const std::string& start_address, const std::vector<std::vector<CellValue>>& values);
bool copy_range(int sheet_id, const std::string& source_range, const std::string& target_start_address);
bool clear_range(int sheet_id, const std::string& range);
int range_row_count(const std::string& range);
int range_column_count(const std::string& range);

bool insert_row(int sheet_id, int row);
bool delete_row(int sheet_id, int row);
bool insert_column(int sheet_id, const std::string& column);
bool delete_column(int sheet_id, const std::string& column);
bool set_range_bold(int sheet_id, const std::string& range, bool bold);
bool set_range_font_color(int sheet_id, const std::string& range, const std::string& color);
bool set_range_background(int sheet_id, const std::string& range, const std::string& color);
bool set_range_number_format(int sheet_id, const std::string& range, const std::string& format);
bool set_range_border(int sheet_id, const std::string& range, const std::string& style);
bool set_range_centered(int sheet_id, const std::string& range);
bool set_range_wrap(int sheet_id, const std::string& range, bool wrap);
bool set_column_width(int sheet_id, const std::string& column, double width);
bool set_row_height(int sheet_id, int row, double height);
bool auto_width(int sheet_id, const std::string& range);
bool merge_range(int sheet_id, const std::string& range);
bool unmerge_range(int sheet_id, const std::string& range);
bool set_filter(int sheet_id, const std::string& range);
bool clear_filter(int sheet_id);
bool sort_range(int sheet_id, const std::string& range, const std::string& column, bool ascending);
bool remove_duplicates(int sheet_id, const std::string& range, const std::vector<int>& one_based_columns);
bool make_table(int sheet_id, const std::string& range, const std::string& name);
bool request_recalculation(int workbook_id);

std::vector<std::vector<CellValue>> read_csv(const std::string& path);
bool write_csv_spreadsheet(const std::string& path,const std::vector<std::vector<CellValue>>& rows);
bool range_to_csv_spreadsheet(int sheet_id,const std::string& range,const std::string& path);
bool write_csv(const std::string& path, const std::vector<std::vector<CellValue>>& rows);
bool csv_to_sheet(int sheet_id, const std::string& path, const std::string& start_address);
bool range_to_csv(int sheet_id, const std::string& range, const std::string& path);

std::string sum_formula(const std::string& range);
std::string average_formula(const std::string& range);
std::string count_formula(const std::string& range);
std::string conditional_sum_formula(const std::string& sum_range, const std::string& condition_range, const std::string& condition);
double date_serial(const std::string& iso_date);
std::string date_from_serial(double serial);

std::string last_error();
bool has_error();
void clear_error();

CellValue make_text(std::string value);
CellValue make_number(double value);
CellValue make_bool(bool value);
CellValue make_formula(std::string value);
CellValue make_blank();
std::string cell_value_to_string(const CellValue& value);

std::optional<std::pair<int, int>> parse_cell_address(const std::string& address);
std::optional<RangeRef> parse_range(const std::string& range);
std::string cell_address(int row, int col);

} // namespace jp_cel
