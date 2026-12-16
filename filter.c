#include "filter.h"

bool ALLOW_WILD_CARD = true;

static void free_string_list(char** items, int count) {
    for (int i = 0; i < count; i++) {
        free(items[i]);
    }
    free(items);
}

static void ensure_raw_field_capacity(Filter* filter, int needed) {
    if (needed <= filter->raw_field_capacity) {
        return;
    }

    int new_capacity = filter->raw_field_capacity ? filter->raw_field_capacity : 16;
    while (new_capacity < needed) {
        new_capacity *= 2;
    }

    RawFieldSlice* resized = realloc(filter->raw_fields, sizeof(RawFieldSlice) * (size_t)new_capacity);
    if (!resized) {
        fprintf(stderr, "Error: Memory allocation failed\n");
        exit(1);
    }
    filter->raw_fields = resized;
    filter->raw_field_capacity = new_capacity;
}

static void ensure_raw_arena_capacity(Filter* filter, size_t needed) {
    if (needed <= filter->raw_arena_capacity) {
        return;
    }

    size_t new_capacity = filter->raw_arena_capacity ? filter->raw_arena_capacity : 4096;
    while (new_capacity < needed) {
        new_capacity *= 2;
    }

    char* resized = realloc(filter->raw_arena, new_capacity);
    if (!resized) {
        fprintf(stderr, "Error: Memory allocation failed\n");
        exit(1);
    }
    filter->raw_arena = resized;
    filter->raw_arena_capacity = new_capacity;
}

static void ensure_json_header_capacity(Filter* filter, int needed) {
    if (needed <= filter->json_header_capacity) {
        return;
    }

    int new_capacity = filter->json_header_capacity ? filter->json_header_capacity : 16;
    while (new_capacity < needed) {
        new_capacity *= 2;
    }

    filter->json_headers = realloc(filter->json_headers, sizeof(char*) * (size_t)new_capacity);
    for (int i = filter->json_header_capacity; i < new_capacity; i++) {
        filter->json_headers[i] = NULL;
    }
    filter->json_header_capacity = new_capacity;
}

static inline void reset_raw_fields(Filter* filter) {
    filter->raw_field_count = 0;
    filter->raw_arena_used = 0;
}

static inline const char* get_raw_field_ptr(const Filter* filter, int index) {
    return filter->raw_arena + filter->raw_fields[index].offset;
}

static int header_name_exists(Filter* filter, const char* name, int limit) {
    for (int i = 0; i < limit; i++) {
        if (filter->json_headers[i] && strcmp(filter->json_headers[i], name) == 0) {
            return 1;
        }
    }
    return 0;
}

static void assign_unique_json_header(Filter* filter, int index, const char* source, int fallback_col) {
    char base_name[256];
    char unique_name[288];

    if (source && source[0] != '\0') {
        strncpy(base_name, source, sizeof(base_name) - 1);
        base_name[sizeof(base_name) - 1] = '\0';
    } else {
        snprintf(base_name, sizeof(base_name), "col_%d", fallback_col + 1);
    }

    strncpy(unique_name, base_name, sizeof(unique_name) - 1);
    unique_name[sizeof(unique_name) - 1] = '\0';

    for (int suffix = 2; header_name_exists(filter, unique_name, index); suffix++) {
        snprintf(unique_name, sizeof(unique_name), "%s__%d", base_name, suffix);
    }

    free(filter->json_headers[index]);
    filter->json_headers[index] = strdup(unique_name);
}

static void ensure_json_header_names(Filter* filter, int count) {
    ensure_json_header_capacity(filter, count);
    for (int i = filter->json_header_count; i < count; i++) {
        assign_unique_json_header(filter, i, NULL, i);
    }
    if (filter->json_header_count < count) {
        filter->json_header_count = count;
    }
}

static void capture_json_headers(Filter* filter) {
    ensure_json_header_capacity(filter, filter->raw_field_count);
    for (int i = 0; i < filter->raw_field_count; i++) {
        assign_unique_json_header(filter, i, get_raw_field_ptr(filter, i), i);
    }
    filter->json_header_count = filter->raw_field_count;
}

static Filter* filter_init_common(FilterMode mode, OutputFormat output_format) {
    Filter* filter = (Filter*)malloc(sizeof(Filter));
    if (!filter) {
        return NULL;
    }

    filter->mode = mode;
    filter->output_format = output_format;
    filter->owns_fp = false;
    filter->col_count = 0;
    filter->row_count = 0;
    filter->valid_col_count = 0;
    filter->max_emitted_cols = 0;
    filter->max_rows = 0;
    filter->stop_requested = false;
    filter->truncated = false;
    filter->output_limit_hit = false;
    filter->bytes_written = 0;
    filter->max_output_bytes = 0;
    filter->shared_output_bytes = NULL;
    filter->buffer_pos = 0;
    filter->raw_fields = NULL;
    filter->raw_field_count = 0;
    filter->raw_field_capacity = 0;
    filter->raw_arena = NULL;
    filter->raw_arena_used = 0;
    filter->raw_arena_capacity = 0;
    filter->json_headers = NULL;
    filter->json_header_count = 0;
    filter->json_header_capacity = 0;
    filter->json_headers_captured = false;
    filter->pending_row = NULL;
    filter->pending_row_len = 0;
    filter->pending_row_capacity = 0;

    // 명시적으로 모든 포인터를 NULL로 초기화
    for (int i = 0; i < MAX_COLUMNS; i++) {
        filter->headers[i].name = NULL;
        filter->headers[i].is_valid = 0;
    }

    return filter;
}

Filter* filter_init_stream(FILE* fp, FilterMode mode, OutputFormat output_format) {
    Filter* filter = filter_init_common(mode, output_format);
    if (!filter) {
        return NULL;
    }

    filter->fp = fp;
    filter->owns_fp = false;
    return filter;
}

Filter* filter_init(const char* filename, FilterMode mode, OutputFormat output_format) {
    Filter* filter = filter_init_common(mode, output_format);
    if (!filter) {
        return NULL;
    }

    filter->fp = fopen(filename, "w");
    if (!filter->fp) {
        free(filter);
        return NULL;
    }

    filter->owns_fp = true;
    return filter;
}

// 시트명이 유효한 문자만 포함하는지 확인 (A-Z, a-z, 0-9, -, _, *)
int is_valid_name(const char* name) {
    for (int i = 0; name[i] != '\0'; i++) {
        char c = name[i];
        if (!((c >= 'A' && c <= 'Z') ||
              (c >= 'a' && c <= 'z') ||
              (c >= '0' && c <= '9') ||
              c == '-' || c == '_' || (ALLOW_WILD_CARD && c == '*'))) {
            return 0;  // 유효하지 않은 문자 발견
        }
    }

    return name[0] != '\0';  // 모든 문자가 유효함
}

void filter_close(Filter* filter) {
    // 버퍼에 남은 데이터 플러시
    if (filter->buffer_pos > 0) {
        fwrite(filter->line_buffer, 1, filter->buffer_pos, filter->fp);
        filter->buffer_pos = 0;
    }

    if (filter->owns_fp) {
        fclose(filter->fp);
    }
    // 헤더 이름들 해제
    for (int i = 0; i < MAX_COLUMNS; i++) {
        if (filter->headers[i].name) {
            free((char*)filter->headers[i].name);
        }
    }
    free(filter->raw_fields);
    free(filter->raw_arena);
    free_string_list(filter->json_headers, filter->json_header_count);
    free(filter->pending_row);
    free(filter);
}

// 문자열에서 * 문자 제거
void remove_wildcards(const char* input, char* output, int max_len) {
    int j = 0;
    for (int i = 0; input[i] && j < max_len - 1; i++) {
        if (input[i] != '*') {
            output[j++] = input[i];
        }
    }
    output[j] = '\0';
}

static bool can_fit_output_bytes(const Filter* filter, size_t len) {
    size_t current_total = filter->shared_output_bytes ? *filter->shared_output_bytes : filter->bytes_written;

    if (filter->max_output_bytes == 0) {
        return true;
    }

    return len <= filter->max_output_bytes && current_total <= filter->max_output_bytes - len;
}

static bool reserve_output_bytes(Filter* filter, size_t len) {
    if (!can_fit_output_bytes(filter, len)) {
        filter->truncated = true;
        filter->stop_requested = true;
        filter->output_limit_hit = true;
        return false;
    }

    filter->bytes_written += len;
    if (filter->shared_output_bytes) {
        *filter->shared_output_bytes += len;
    }
    return true;
}

static inline void write_to_buffer_raw(Filter* filter, const char* str, size_t len) {
    if (len == 0) {
        return;
    }

    // 버퍼가 넘칠 경우 먼저 플러시
    if ((size_t)filter->buffer_pos + len >= LINE_BUFFER_SIZE) {
        if (filter->buffer_pos > 0) {
            fwrite(filter->line_buffer, 1, (size_t)filter->buffer_pos, filter->fp);
            filter->buffer_pos = 0;
        }

        // 문자열이 버퍼보다 큰 경우 직접 쓰기
        if (len >= LINE_BUFFER_SIZE) {
            fwrite(str, 1, len, filter->fp);
            return;
        }
    }

    // 버퍼에 추가
    memcpy(filter->line_buffer + filter->buffer_pos, str, len);
    filter->buffer_pos += (int)len;
}

// 버퍼에 문자열을 추가하는 헬퍼 함수
static inline void append_to_buffer(Filter* filter, const char* str, int len) {
    if (filter->stop_requested || len <= 0) {
        return;
    }

    if (!reserve_output_bytes(filter, (size_t)len)) {
        return;
    }

    write_to_buffer_raw(filter, str, (size_t)len);
}

static void append_to_pending_row(Filter* filter, const char* str, size_t len) {
    if (len == 0) {
        return;
    }

    size_t needed = filter->pending_row_len + len;
    if (needed > filter->pending_row_capacity) {
        size_t new_capacity = filter->pending_row_capacity ? filter->pending_row_capacity : 1024;
        while (new_capacity < needed) {
            new_capacity *= 2;
        }
        char* resized = realloc(filter->pending_row, new_capacity);
        if (!resized) {
            fprintf(stderr, "Error: Memory allocation failed\n");
            exit(1);
        }
        filter->pending_row = resized;
        filter->pending_row_capacity = new_capacity;
    }

    memcpy(filter->pending_row + filter->pending_row_len, str, len);
    filter->pending_row_len = needed;
}

static inline void append_game_db_bytes(Filter* filter, const char* str, int len) {
    if (filter->stop_requested || len <= 0) {
        return;
    }

    if (filter->max_output_bytes > 0) {
        append_to_pending_row(filter, str, (size_t)len);
    } else {
        write_to_buffer_raw(filter, str, (size_t)len);
        filter->bytes_written += (size_t)len;
        if (filter->shared_output_bytes) {
            *filter->shared_output_bytes += (size_t)len;
        }
    }
}

static size_t measure_csv_field_bytes(const char* data) {
    size_t len = 0;
    size_t quotes = 0;
    bool needs_quotes = false;

    for (const char* pos = data; *pos; pos++) {
        len++;
        if (*pos == '"') {
            needs_quotes = true;
            quotes++;
        } else if (*pos == ',' || *pos == '\n' || *pos == '\r') {
            needs_quotes = true;
        }
    }

    return needs_quotes ? (len + quotes + 2) : len;
}

static size_t measure_json_string_bytes(const char* data) {
    size_t len = 2; // opening and closing quotes
    for (const unsigned char* pos = (const unsigned char*)data; *pos; pos++) {
        switch (*pos) {
            case '\\':
            case '"':
            case '\b':
            case '\f':
            case '\n':
            case '\r':
            case '\t':
                len += 2;
                break;
            default:
                len += (*pos < 0x20) ? 6 : 1;
                break;
        }
    }
    return len;
}

static size_t measure_raw_row_bytes(const Filter* filter, int field_count) {
    size_t total = 0;

    if (filter->output_format == OUTPUT_FORMAT_JSONL) {
        total = 3; // "{}\n"
        for (int i = 0; i < field_count; i++) {
            const char* value = i < filter->raw_field_count ? get_raw_field_ptr(filter, i) : "";
            if (i > 0) {
                total += 1; // ","
            }
            total += measure_json_string_bytes(filter->json_headers[i]);
            total += 1; // ":"
            total += measure_json_string_bytes(value);
        }
        return total;
    }

    for (int i = 0; i < filter->raw_field_count; i++) {
        if (i > 0) {
            total += 1;
        }
        if (filter->output_format == OUTPUT_FORMAT_CSV) {
            total += measure_csv_field_bytes(get_raw_field_ptr(filter, i));
        } else {
            total += filter->raw_fields[i].len;
        }
    }
    total += 1; // "\n"
    return total;
}

static inline void write_unbounded_bytes(Filter* filter, const char* str, size_t len) {
    if (len == 0) {
        return;
    }
    write_to_buffer_raw(filter, str, len);
    filter->bytes_written += len;
    if (filter->shared_output_bytes) {
        *filter->shared_output_bytes += len;
    }
}

static void append_csv_field_len(Filter* filter, const char* data, size_t len) {
    int needs_quotes = 0;
    const char* end = data + len;
    for (const char* pos = data; pos < end; pos++) {
        if (*pos == '"' || *pos == ',' || *pos == '\n' || *pos == '\r') {
            needs_quotes = 1;
            break;
        }
    }

    if (!needs_quotes) {
        if (filter->max_output_bytes == 0) {
            write_unbounded_bytes(filter, data, len);
        } else {
            append_to_buffer(filter, data, (int)len);
        }
        return;
    }

    if (filter->max_output_bytes == 0) {
        write_unbounded_bytes(filter, "\"", 1);
        const char* run_start = data;
        for (const char* pos = data; pos < end; pos++) {
            if (*pos == '"') {
                if (pos > run_start) {
                    write_unbounded_bytes(filter, run_start, (size_t)(pos - run_start));
                }
                write_unbounded_bytes(filter, "\"\"", 2);
                run_start = pos + 1;
            }
        }
        if (end > run_start) {
            write_unbounded_bytes(filter, run_start, (size_t)(end - run_start));
        }
        write_unbounded_bytes(filter, "\"", 1);
        return;
    }

    append_to_buffer(filter, "\"", 1);
    const char* run_start = data;
    for (const char* pos = data; pos < end; pos++) {
        if (*pos == '"') {
            if (pos > run_start) {
                append_to_buffer(filter, run_start, (int)(pos - run_start));
            }
            append_to_buffer(filter, "\"\"", 2);
            run_start = pos + 1;
        }
    }
    if (end > run_start) {
        append_to_buffer(filter, run_start, (int)(end - run_start));
    }
    append_to_buffer(filter, "\"", 1);
}

static void append_json_string_len(Filter* filter, const char* data, size_t len) {
    const unsigned char* end = (const unsigned char*)(data + len);
    append_to_buffer(filter, "\"", 1);
    const unsigned char* run_start = (const unsigned char*)data;
    const unsigned char* pos = run_start;
    for (; pos < end; pos++) {
        const char* esc = NULL;
        switch (*pos) {
            case '\\': esc = "\\\\"; break;
            case '"':  esc = "\\\""; break;
            case '\b': esc = "\\b";  break;
            case '\f': esc = "\\f";  break;
            case '\n': esc = "\\n";  break;
            case '\r': esc = "\\r";  break;
            case '\t': esc = "\\t";  break;
            default:
                if (*pos < 0x20) {
                    if (pos > run_start) {
                        append_to_buffer(filter, (const char*)run_start, (int)(pos - run_start));
                    }
                    char escaped[7];
                    snprintf(escaped, sizeof(escaped), "\\u%04x", *pos);
                    append_to_buffer(filter, escaped, 6);
                    run_start = pos + 1;
                }
                break;
        }
        if (esc) {
            if (pos > run_start) {
                append_to_buffer(filter, (const char*)run_start, (int)(pos - run_start));
            }
            append_to_buffer(filter, esc, 2);
            run_start = pos + 1;
        }
    }
    if (pos > run_start) {
        append_to_buffer(filter, (const char*)run_start, (int)(pos - run_start));
    }
    append_to_buffer(filter, "\"", 1);
}

static inline void filter_push_raw_len(Filter* filter, const char* data, size_t len) {
    if (filter->stop_requested) {
        return;
    }

    // 무제한 TSV/CSV는 별도 행 버퍼링 없이 line_buffer로 즉시 스트리밍
    if (filter->output_format != OUTPUT_FORMAT_JSONL && filter->max_output_bytes == 0) {
        if (filter->col_count > 0) {
            write_unbounded_bytes(filter, filter->output_format == OUTPUT_FORMAT_CSV ? "," : "\t", 1);
        }
        if (filter->output_format == OUTPUT_FORMAT_CSV) {
            append_csv_field_len(filter, data, len);
        } else if (len > 0) {
            write_unbounded_bytes(filter, data, len);
        }
        filter->col_count++;
        return;
    }

    ensure_raw_field_capacity(filter, filter->raw_field_count + 1);
    ensure_raw_arena_capacity(filter, filter->raw_arena_used + len + 1);

    size_t offset = filter->raw_arena_used;
    if (len > 0) {
        memcpy(filter->raw_arena + offset, data, len);
    }
    filter->raw_arena[offset + len] = '\0';
    filter->raw_arena_used = offset + len + 1;

    filter->raw_fields[filter->raw_field_count].offset = offset;
    filter->raw_fields[filter->raw_field_count].len = len;
    filter->raw_field_count++;
    filter->col_count++;
}

bool filter_is_col_valid_for_data(const Filter* filter, int col) {
    if (!filter || filter->row_count == 0) {
        return true;
    }
    return col >= 0 && col < MAX_COLUMNS && filter->headers[col].is_valid;
}

void filter_push_len(Filter* filter, const char* data, int len) {
    if (!filter || !data || filter->stop_requested) {
        return;
    }

    if (len < 0) {
        len = (int)strlen(data);
    }

    if (filter->max_rows > 0 && filter->row_count >= filter->max_rows) {
        filter->truncated = true;
        filter->stop_requested = true;
        return;
    }

    if (filter->mode == FILTER_MODE_RAW) {
        filter_push_raw_len(filter, data, (size_t)len);
        return;
    }

    if (filter->col_count >= MAX_COLUMNS) {
        filter->col_count++;
        return;
    }

    if (filter->row_count == 0) {
        filter->headers[filter->col_count].name = strdup(data);
        if (!filter->headers[filter->col_count].name) {
            fprintf(stderr, "Error: Memory allocation failed\n");
            exit(1);
        }
        filter->headers[filter->col_count].is_valid = is_valid_name(data);
    }

    if (filter->headers[filter->col_count].is_valid) {
        if (filter->valid_col_count > 0) {
            append_game_db_bytes(filter, "\t", 1);
        }

        // 헤더 행(첫 번째 행)에서만 * 문자 제거
        if (filter->row_count == 0) {
            char cleaned_data[MAX_COLUMNS * 10];  // 충분한 버퍼 크기
            remove_wildcards(data, cleaned_data, sizeof(cleaned_data));
            int cleaned_len = (int)strlen(cleaned_data);
            append_game_db_bytes(filter, cleaned_data, cleaned_len);
        } else {
            append_game_db_bytes(filter, data, len);
        }

        filter->valid_col_count++;
    }

    filter->col_count++;
}

void filter_push(Filter* filter, const char* data) {
    if (!filter || !data) {
        return;
    }
    filter_push_len(filter, data, (int)strlen(data));
}

void filter_finish_line(Filter* filter) {
    int emitted_cols;

    if (!filter) {
        return;
    }

    if (filter->stop_requested && filter->col_count == 0 && filter->raw_field_count == 0) {
        return;
    }

    if (filter->max_rows > 0 && filter->row_count >= filter->max_rows) {
        filter->truncated = true;
        filter->stop_requested = true;
        if (filter->mode == FILTER_MODE_RAW) {
            reset_raw_fields(filter);
        } else {
            filter->pending_row_len = 0;
        }
        filter->col_count = 0;
        filter->valid_col_count = 0;
        return;
    }

    if (filter->mode == FILTER_MODE_RAW) {
        if (filter->output_format != OUTPUT_FORMAT_JSONL && filter->max_output_bytes == 0) {
            emitted_cols = filter->col_count;
            if (emitted_cols > filter->max_emitted_cols) {
                filter->max_emitted_cols = emitted_cols;
            }
            write_unbounded_bytes(filter, "\n", 1);
            filter->row_count++;
            filter->col_count = 0;
            filter->valid_col_count = 0;
            return;
        }

        emitted_cols = filter->raw_field_count;

        if (filter->output_format == OUTPUT_FORMAT_JSONL) {
            if (!filter->json_headers_captured) {
                if (emitted_cols > filter->max_emitted_cols) {
                    filter->max_emitted_cols = emitted_cols;
                }
                capture_json_headers(filter);
                filter->json_headers_captured = true;
                reset_raw_fields(filter);
                filter->col_count = 0;
                filter->valid_col_count = 0;
                return;
            }

            int field_count = filter->raw_field_count;
            if (field_count < filter->json_header_count) {
                field_count = filter->json_header_count;
            } else {
                ensure_json_header_names(filter, field_count);
            }

            if (filter->max_output_bytes > 0) {
                size_t row_bytes = measure_raw_row_bytes(filter, field_count);
                if (!can_fit_output_bytes(filter, row_bytes)) {
                    filter->truncated = true;
                    filter->stop_requested = true;
                    filter->output_limit_hit = true;
                    reset_raw_fields(filter);
                    filter->col_count = 0;
                    filter->valid_col_count = 0;
                    return;
                }
            }

            if (field_count > filter->max_emitted_cols) {
                filter->max_emitted_cols = field_count;
            }

            append_to_buffer(filter, "{", 1);
            for (int i = 0; i < field_count; i++) {
                const char* value = i < filter->raw_field_count ? get_raw_field_ptr(filter, i) : "";
                size_t val_len = i < filter->raw_field_count ? filter->raw_fields[i].len : 0;
                if (i > 0) {
                    append_to_buffer(filter, ",", 1);
                }
                append_json_string_len(filter, filter->json_headers[i], strlen(filter->json_headers[i]));
                append_to_buffer(filter, ":", 1);
                append_json_string_len(filter, value, val_len);
            }
            append_to_buffer(filter, "}\n", 2);
        } else {
            if (filter->max_output_bytes > 0) {
                size_t row_bytes = measure_raw_row_bytes(filter, filter->raw_field_count);
                if (!can_fit_output_bytes(filter, row_bytes)) {
                    filter->truncated = true;
                    filter->stop_requested = true;
                    filter->output_limit_hit = true;
                    reset_raw_fields(filter);
                    filter->col_count = 0;
                    filter->valid_col_count = 0;
                    return;
                }
            }

            if (emitted_cols > filter->max_emitted_cols) {
                filter->max_emitted_cols = emitted_cols;
            }

            for (int i = 0; i < filter->raw_field_count; i++) {
                if (i > 0) {
                    if (filter->output_format == OUTPUT_FORMAT_CSV) {
                        append_to_buffer(filter, ",", 1);
                    } else {
                        append_to_buffer(filter, "\t", 1);
                    }
                }

                if (filter->output_format == OUTPUT_FORMAT_CSV) {
                    append_csv_field_len(filter, get_raw_field_ptr(filter, i), filter->raw_fields[i].len);
                } else {
                    append_to_buffer(filter, get_raw_field_ptr(filter, i), (int)filter->raw_fields[i].len);
                }
            }
            append_to_buffer(filter, "\n", 1);
        }

        reset_raw_fields(filter);
        filter->row_count++;
        filter->col_count = 0;
        filter->valid_col_count = 0;
        return;
    }

    emitted_cols = filter->valid_col_count;

    if (filter->max_output_bytes > 0) {
        append_to_pending_row(filter, "\n", 1);
        if (!reserve_output_bytes(filter, filter->pending_row_len)) {
            filter->pending_row_len = 0;
            filter->col_count = 0;
            filter->valid_col_count = 0;
            return;
        }
        write_to_buffer_raw(filter, filter->pending_row, filter->pending_row_len);
        filter->pending_row_len = 0;
    } else {
        write_to_buffer_raw(filter, "\n", 1);
        filter->bytes_written += 1;
        if (filter->shared_output_bytes) {
            *filter->shared_output_bytes += 1;
        }
    }

    if (emitted_cols > filter->max_emitted_cols) {
        filter->max_emitted_cols = emitted_cols;
    }

    filter->row_count++;
    filter->col_count = 0;
    filter->valid_col_count = 0;
}

void filter_set_limits(Filter* filter, int max_rows, size_t max_output_bytes, size_t* shared_output_bytes) {
    filter->max_rows = max_rows;
    filter->max_output_bytes = max_output_bytes;
    filter->shared_output_bytes = shared_output_bytes;
}

bool filter_should_stop(const Filter* filter) {
    return filter && filter->stop_requested;
}

bool filter_was_truncated(const Filter* filter) {
    return filter && filter->truncated;
}

bool filter_hit_output_limit(const Filter* filter) {
    return filter && filter->output_limit_hit;
}

int filter_row_count(const Filter* filter) {
    return filter ? filter->row_count : 0;
}

int filter_max_cols(const Filter* filter) {
    return filter ? filter->max_emitted_cols : 0;
}

size_t filter_bytes_written(const Filter* filter) {
    return filter ? filter->bytes_written : 0;
}
