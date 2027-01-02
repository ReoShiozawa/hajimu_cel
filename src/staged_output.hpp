#pragma once

#include <cerrno>
#include <cstdio>
#include <cstdint>
#include <filesystem>
#include <ios>
#include <utility>
#include <string>
#include <system_error>
#ifdef _WIN32
#ifndef NOMINMAX
#define NOMINMAX
#endif
#include <windows.h>
#include <fcntl.h>
#include <io.h>
#include <random>
#include <sys/stat.h>
#else
#include <fcntl.h>
#include <unistd.h>
#endif

namespace jp_cel::detail {

// Keep the original exclusive file descriptor throughout the write. A staging
// file is never reopened by its name, and its destination is published once.
class StagedOutput {
public:
    explicit StagedOutput(const std::filesystem::path& directory) {
        int fd = -1;
#ifdef _WIN32
        std::random_device entropy;
        for (int attempt = 0; attempt < 32; ++attempt) {
            auto leaf = L".jp-cel-" + std::to_wstring(entropy()) + L"-" +
                        std::to_wstring(entropy()) + L".tmp";
            auto candidate = directory / leaf;
            fd = _wopen(candidate.c_str(), _O_WRONLY | _O_CREAT | _O_EXCL |
                        _O_BINARY | _O_NOINHERIT, _S_IREAD | _S_IWRITE);
            if (fd >= 0) { path_ = std::move(candidate); break; }
            if (errno != EEXIST) break;
        }
        if (fd < 0) return;
        file_ = _fdopen(fd, "wb");
        if (!file_) _close(fd);
#else
        auto name = (directory / ".jp-cel-XXXXXX").string();
        fd = ::mkstemp(name.data());
        if (fd < 0) return;
        path_ = std::move(name);
        if (::fcntl(fd, F_SETFD, FD_CLOEXEC) == 0) file_ = ::fdopen(fd, "wb");
        if (!file_) ::close(fd);
#endif
    }
    StagedOutput(const StagedOutput&) = delete;
    StagedOutput& operator=(const StagedOutput&) = delete;
    ~StagedOutput() {
        if (file_) std::fclose(file_);
        if (!path_.empty()) {
            std::error_code ignored;
            std::filesystem::remove(path_, ignored);
        }
    }

    explicit operator bool() const { return file_ && !std::ferror(file_) && !failed_; }
    void put(char byte) { write(&byte, 1); }
    void write(const char* data, std::streamsize length) {
        if (!*this || length < 0) { failed_ = true; return; }
        size_t n = static_cast<size_t>(length);
        if (std::fwrite(data, 1, n, file_) != n) { failed_ = true; return; }
        position_ += n;
    }
    uint64_t tellp() const { return position_; }
    void flush() { if (!*this || std::fflush(file_) != 0) failed_ = true; }

    bool publish(const std::filesystem::path& target, bool replace = true) {
        flush();
        if (!*this) return false;
#ifdef _WIN32
        if (_commit(_fileno(file_)) != 0) return false;
#else
        if (::fsync(::fileno(file_)) != 0) return false;
#endif
        int closed = std::fclose(file_);
        file_ = nullptr;
        if (closed != 0) return false;
#ifdef _WIN32
        if (!MoveFileExW(path_.c_str(), target.c_str(), (replace ? MOVEFILE_REPLACE_EXISTING : 0) | MOVEFILE_WRITE_THROUGH)) return false;
#else
        if (!replace) {
            // link is atomic and fails even if a competing creator wins after our initial checks.
            if (::link(path_.c_str(), target.c_str()) != 0) return false;
            return true; // The destructor unlinks only our original staging name.
        }
        if (::rename(path_.c_str(), target.c_str()) != 0) return false;
#endif
        path_.clear();
        return true;
    }
private:
    std::filesystem::path path_;
    std::FILE* file_ = nullptr;
    uint64_t position_ = 0;
    bool failed_ = false;
};
}
