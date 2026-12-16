#pragma once

// *** MINIZ
#include <zlib.h>

// ZIP file structures
#pragma pack(push, 1)
typedef struct {
    uint32_t signature;
    uint16_t version;
    uint16_t flags;
    uint16_t method;
    uint16_t time;
    uint16_t date;
    uint32_t crc32;
    uint32_t comp_size;
    uint32_t uncomp_size;
    uint16_t name_len;
    uint16_t extra_len;
} mz_zip_local_file_header;

typedef struct {
    uint32_t signature;
    uint16_t version_made_by;
    uint16_t version_needed;
    uint16_t flags;
    uint16_t method;
    uint16_t time;
    uint16_t date;
    uint32_t crc32;
    uint32_t comp_size;
    uint32_t uncomp_size;
    uint16_t name_len;
    uint16_t extra_len;
    uint16_t comment_len;
    uint16_t disk_start;
    uint16_t internal_attr;
    uint32_t external_attr;
    uint32_t local_header_offset;
} mz_zip_central_dir_entry;

typedef struct {
    uint32_t signature;
    uint16_t disk_num;
    uint16_t central_dir_disk;
    uint16_t entries_this_disk;
    uint16_t total_entries;
    uint32_t central_dir_size;
    uint32_t central_dir_offset;
    uint16_t comment_len;
} mz_zip_end_central_dir;
#pragma pack(pop)

#define MZ_ZIP_MAX_ENTRY_UNCOMP_SIZE (512ULL * 1024ULL * 1024ULL)
#define MZ_ZIP_MAX_COMMENT_LEN 65535U

typedef struct {
    FILE* file;
    uint64_t file_size;
    uint32_t total_entries;
    uint32_t central_dir_offset;
    uint32_t central_dir_size;
    mz_zip_central_dir_entry* entries;
    unsigned char* central_dir_buf;
    const char** entry_names;
} mz_zip_archive;

// Function declarations
int mz_zip_reader_init_file(mz_zip_archive* zip, const char* filename);
void mz_zip_reader_end(mz_zip_archive* zip);
int mz_zip_reader_locate_file(mz_zip_archive* zip, const char* name, int* file_index);
int mz_zip_reader_extract_to_mem(mz_zip_archive* zip, int file_index, void* buf, size_t buf_size);
int mz_zip_reader_extract_prefix_to_mem(mz_zip_archive* zip, int file_index, void* buf, size_t max_bytes, size_t* out_size);
size_t mz_zip_reader_get_file_size(mz_zip_archive* zip, int file_index);

// Implementation
int mz_zip_reader_init_file(mz_zip_archive* zip, const char* filename) {
    memset(zip, 0, sizeof(*zip));

    zip->file = fopen(filename, "rb");
    if (!zip->file) return 0;

    if (fseek(zip->file, 0, SEEK_END) != 0) {
        fclose(zip->file);
        zip->file = NULL;
        return 0;
    }

    long file_size = ftell(zip->file);
    if (file_size < (long)sizeof(mz_zip_end_central_dir)) {
        fclose(zip->file);
        zip->file = NULL;
        return 0;
    }
    zip->file_size = (uint64_t)file_size;

    // Fast path: 0-byte archive comment (standard XLSX)
    mz_zip_end_central_dir end_dir;
    int found_eocd = 0;
    if (fseek(zip->file, -(long)sizeof(mz_zip_end_central_dir), SEEK_END) == 0 &&
        fread(&end_dir, sizeof(end_dir), 1, zip->file) == 1 &&
        end_dir.signature == 0x06054b50 &&
        end_dir.comment_len == 0) {
        found_eocd = 1;
    }

    // Fallback: scan backwards up to 64KB + 22B for archives with a ZIP comment
    if (!found_eocd) {
        size_t max_tail = sizeof(mz_zip_end_central_dir) + MZ_ZIP_MAX_COMMENT_LEN;
        size_t search_len = zip->file_size < max_tail ? (size_t)zip->file_size : max_tail;
        unsigned char* tail_buf = malloc(search_len);
        if (!tail_buf) {
            mz_zip_reader_end(zip);
            return 0;
        }

        if (fseek(zip->file, (long)(zip->file_size - search_len), SEEK_SET) != 0 ||
            fread(tail_buf, search_len, 1, zip->file) != 1) {
            free(tail_buf);
            mz_zip_reader_end(zip);
            return 0;
        }

        size_t pos = search_len - sizeof(mz_zip_end_central_dir);
        for (;;) {
            if (tail_buf[pos] == 0x50 && tail_buf[pos + 1] == 0x4b &&
                tail_buf[pos + 2] == 0x05 && tail_buf[pos + 3] == 0x06) {
                mz_zip_end_central_dir candidate;
                memcpy(&candidate, tail_buf + pos, sizeof(candidate));
                if (pos + sizeof(mz_zip_end_central_dir) + candidate.comment_len == search_len &&
                    (uint64_t)candidate.central_dir_offset <= zip->file_size &&
                    (uint64_t)candidate.central_dir_size <= zip->file_size - (uint64_t)candidate.central_dir_offset) {
                    end_dir = candidate;
                    found_eocd = 1;
                    break;
                }
            }
            if (pos == 0) {
                break;
            }
            pos--;
        }

        free(tail_buf);
    }

    if (!found_eocd ||
        end_dir.total_entries == 0xFFFF ||
        end_dir.central_dir_offset == 0xFFFFFFFF ||
        end_dir.central_dir_size == 0xFFFFFFFF) {
        mz_zip_reader_end(zip);
        return 0;
    }

    zip->total_entries = end_dir.total_entries;
    zip->central_dir_offset = end_dir.central_dir_offset;
    zip->central_dir_size = end_dir.central_dir_size;

    if (zip->total_entries == 0) {
        return 1;
    }

    if ((uint64_t)zip->central_dir_offset > zip->file_size ||
        (uint64_t)zip->central_dir_size > zip->file_size - (uint64_t)zip->central_dir_offset ||
        zip->central_dir_size == 0) {
        mz_zip_reader_end(zip);
        return 0;
    }

    // Read entire central directory into memory once to avoid O(N^2) seeks
    zip->central_dir_buf = malloc(zip->central_dir_size);
    zip->entries = malloc(sizeof(mz_zip_central_dir_entry) * zip->total_entries);
    zip->entry_names = malloc(sizeof(const char*) * zip->total_entries);
    if (!zip->central_dir_buf || !zip->entries || !zip->entry_names) {
        mz_zip_reader_end(zip);
        return 0;
    }

    if (fseek(zip->file, (long)zip->central_dir_offset, SEEK_SET) != 0 ||
        fread(zip->central_dir_buf, zip->central_dir_size, 1, zip->file) != 1) {
        mz_zip_reader_end(zip);
        return 0;
    }

    size_t offset = 0;
    for (uint32_t i = 0; i < zip->total_entries; i++) {
        if (offset + sizeof(mz_zip_central_dir_entry) > zip->central_dir_size) {
            mz_zip_reader_end(zip);
            return 0;
        }

        memcpy(&zip->entries[i], zip->central_dir_buf + offset, sizeof(mz_zip_central_dir_entry));
        if (zip->entries[i].signature != 0x02014b50 ||
            zip->entries[i].comp_size == 0xFFFFFFFF ||
            zip->entries[i].uncomp_size == 0xFFFFFFFF ||
            zip->entries[i].local_header_offset == 0xFFFFFFFF ||
            (uint64_t)zip->entries[i].local_header_offset >= zip->file_size) {
            mz_zip_reader_end(zip);
            return 0;
        }

        size_t name_offset = offset + sizeof(mz_zip_central_dir_entry);
        size_t tail_len = (size_t)zip->entries[i].name_len +
                          (size_t)zip->entries[i].extra_len +
                          (size_t)zip->entries[i].comment_len;
        if (name_offset + tail_len > zip->central_dir_size) {
            mz_zip_reader_end(zip);
            return 0;
        }

        zip->entry_names[i] = (const char*)(zip->central_dir_buf + name_offset);
        offset = name_offset + tail_len;
    }

    return 1;
}

void mz_zip_reader_end(mz_zip_archive* zip) {
    if (zip->file) fclose(zip->file);
    free(zip->entry_names);
    free(zip->central_dir_buf);
    free(zip->entries);
    memset(zip, 0, sizeof(*zip));
}

static int mz_zip_path_eq_ci(const char* a, const char* b, size_t len) {
    for (size_t i = 0; i < len; i++) {
        unsigned char ca = (unsigned char)a[i];
        unsigned char cb = (unsigned char)b[i];
        if (ca == '\\') ca = '/';
        if (cb == '\\') cb = '/';
        if (ca >= 'A' && ca <= 'Z') ca = (unsigned char)(ca + ('a' - 'A'));
        if (cb >= 'A' && cb <= 'Z') cb = (unsigned char)(cb + ('a' - 'A'));
        if (ca != cb) {
            return 0;
        }
    }
    return 1;
}

int mz_zip_reader_locate_file(mz_zip_archive* zip, const char* name, int* file_index) {
    size_t target_len = strlen(name);

    for (uint32_t i = 0; i < zip->total_entries; i++) {
        if (zip->entries[i].name_len == target_len &&
            memcmp(zip->entry_names[i], name, target_len) == 0) {
            *file_index = (int)i;
            return 1;
        }
    }

    for (uint32_t i = 0; i < zip->total_entries; i++) {
        if (zip->entries[i].name_len == target_len &&
            mz_zip_path_eq_ci(zip->entry_names[i], name, target_len)) {
            *file_index = (int)i;
            return 1;
        }
    }
    return 0;
}

size_t mz_zip_reader_get_file_size(mz_zip_archive* zip, int file_index) {
    if (file_index < 0 || (uint32_t)file_index >= zip->total_entries) {
        return 0;
    }
    return zip->entries[file_index].uncomp_size;
}

int mz_zip_reader_extract_prefix_to_mem(mz_zip_archive* zip, int file_index, void* buf, size_t max_bytes, size_t* out_size) {
    if (!out_size) {
        return 0;
    }
    *out_size = 0;

    if (file_index < 0 || (uint32_t)file_index >= zip->total_entries) {
        return 0;
    }

    mz_zip_central_dir_entry* entry = &zip->entries[file_index];
    if ((uint64_t)entry->local_header_offset + sizeof(mz_zip_local_file_header) > zip->file_size) {
        return 0;
    }
    if (fseek(zip->file, (long)entry->local_header_offset, SEEK_SET) != 0) {
        return 0;
    }

    mz_zip_local_file_header local_header;
    if (fread(&local_header, sizeof(local_header), 1, zip->file) != 1 ||
        local_header.signature != 0x04034b50) {
        return 0;
    }

    uint64_t data_offset = (uint64_t)entry->local_header_offset +
                           sizeof(mz_zip_local_file_header) +
                           (uint64_t)local_header.name_len +
                           (uint64_t)local_header.extra_len;
    uint64_t payload_size = (entry->method == 0) ? (uint64_t)entry->uncomp_size : (uint64_t)entry->comp_size;
    if (data_offset > zip->file_size || payload_size > zip->file_size - data_offset) {
        return 0;
    }

    if (fseek(zip->file, (long)local_header.name_len + local_header.extra_len, SEEK_CUR) != 0) {
        return 0;
    }

    if (max_bytes == 0 || entry->uncomp_size == 0) {
        return 1;
    }

    if (entry->method == 0) {
        size_t to_read = entry->uncomp_size < max_bytes ? entry->uncomp_size : max_bytes;
        if (fread(buf, to_read, 1, zip->file) != 1) {
            return 0;
        }
        *out_size = to_read;
        return 1;
    }

    if (entry->method == 8) {
        if (entry->comp_size == 0) {
            return 0;
        }

        unsigned char in_buf[4096];
        z_stream strm = {0};
        if (inflateInit2(&strm, -MAX_WBITS) != Z_OK) {
            return 0;
        }

        strm.next_out = (Bytef*)buf;
        strm.avail_out = (uInt)max_bytes;
        size_t comp_remaining = entry->comp_size;

        while (strm.avail_out > 0) {
            if (strm.avail_in == 0) {
                if (comp_remaining == 0) {
                    break;
                }
                size_t chunk = comp_remaining < sizeof(in_buf) ? comp_remaining : sizeof(in_buf);
                if (fread(in_buf, chunk, 1, zip->file) != 1) {
                    inflateEnd(&strm);
                    return 0;
                }
                comp_remaining -= chunk;
                strm.next_in = in_buf;
                strm.avail_in = (uInt)chunk;
            }

            int result = inflate(&strm, Z_NO_FLUSH);
            if (result == Z_STREAM_END) {
                break;
            }
            if (result != Z_OK && result != Z_BUF_ERROR) {
                inflateEnd(&strm);
                return 0;
            }
        }

        *out_size = max_bytes - strm.avail_out;
        inflateEnd(&strm);
        return 1;
    }

    return 0;
}

int mz_zip_reader_extract_to_mem(mz_zip_archive* zip, int file_index, void* buf, size_t buf_size) {
    if (file_index < 0 || (uint32_t)file_index >= zip->total_entries) {
        return 0;
    }

    mz_zip_central_dir_entry* entry = &zip->entries[file_index];
    if ((uint64_t)entry->uncomp_size > MZ_ZIP_MAX_ENTRY_UNCOMP_SIZE ||
        entry->uncomp_size > buf_size) {
        return 0;
    }

    if ((uint64_t)entry->local_header_offset + sizeof(mz_zip_local_file_header) > zip->file_size) {
        return 0;
    }

    if (fseek(zip->file, (long)entry->local_header_offset, SEEK_SET) != 0) {
        return 0;
    }
    mz_zip_local_file_header local_header;
    if (fread(&local_header, sizeof(local_header), 1, zip->file) != 1 ||
        local_header.signature != 0x04034b50) {
        return 0;
    }

    uint64_t data_offset = (uint64_t)entry->local_header_offset +
                           sizeof(mz_zip_local_file_header) +
                           (uint64_t)local_header.name_len +
                           (uint64_t)local_header.extra_len;
    uint64_t payload_size = (entry->method == 0) ? (uint64_t)entry->uncomp_size : (uint64_t)entry->comp_size;
    if (data_offset > zip->file_size || payload_size > zip->file_size - data_offset) {
        return 0;
    }

    // Skip filename and extra field
    if (fseek(zip->file, (long)local_header.name_len + local_header.extra_len, SEEK_CUR) != 0) {
        return 0;
    }

    if (entry->method == 0) {
        // Stored (no compression)
        if (entry->uncomp_size == 0) {
            return 1;
        }
        return fread(buf, entry->uncomp_size, 1, zip->file) == 1 ? 1 : 0;
    } else if (entry->method == 8) {
        // Deflate compression - use zlib
        if (entry->comp_size == 0) {
            return entry->uncomp_size == 0 ? 1 : 0;
        }

        char* comp_data = malloc(entry->comp_size);
        if (!comp_data) {
            return 0;
        }
        if (fread(comp_data, entry->comp_size, 1, zip->file) != 1) {
            free(comp_data);
            return 0;
        }

        z_stream strm = {0};
        strm.next_in = (Bytef*)comp_data;
        strm.avail_in = entry->comp_size;
        strm.next_out = (Bytef*)buf;
        strm.avail_out = (uInt)buf_size;

        // Initialize inflateInit2 with negative window bits for raw deflate
        if (inflateInit2(&strm, -MAX_WBITS) != Z_OK) {
            free(comp_data);
            return 0;
        }

        int result = inflate(&strm, Z_FINISH);
        size_t total_out = strm.total_out;
        inflateEnd(&strm);
        free(comp_data);

        return (result == Z_STREAM_END && total_out == entry->uncomp_size) ? 1 : 0;
    } else {
        // Unsupported compression method
        return 0;
    }
}
//*** MINIZ END