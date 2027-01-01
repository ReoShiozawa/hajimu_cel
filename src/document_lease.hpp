#pragma once
#include <filesystem>
#include <fstream>
#include <memory>
#include <string>
#ifdef _WIN32
#include <windows.h>
#else
#include <fcntl.h>
#include <sys/file.h>
#include <sys/stat.h>
#include <unistd.h>
#endif
namespace jp_cel::detail {
// A persistent, empty sidecar gives cooperating editors one lock inode/name.
// Never unlink it after unlocking: a waiter could otherwise lock a different inode.
class DocumentLease {
#ifdef _WIN32
    HANDLE handle=INVALID_HANDLE_VALUE;
#else
    int fd=-1;
#endif
public:
    std::filesystem::path target;
    std::string original;
    explicit DocumentLease(std::filesystem::path file):target(std::move(file)){}
    DocumentLease(const DocumentLease&)=delete;
    ~DocumentLease(){
#ifdef _WIN32
        if(handle!=INVALID_HANDLE_VALUE)CloseHandle(handle);
#else
        if(fd>=0)::close(fd);
#endif
    }
    bool acquire(){
        auto sidecar=target;sidecar+=".jp-cel.lock";
#ifdef _WIN32
        handle=CreateFileW(sidecar.c_str(),GENERIC_READ|GENERIC_WRITE,0,nullptr,OPEN_ALWAYS,
                           FILE_ATTRIBUTE_NORMAL|FILE_FLAG_OPEN_REPARSE_POINT,nullptr);
        BY_HANDLE_FILE_INFORMATION info{};
        return handle!=INVALID_HANDLE_VALUE && GetFileType(handle)==FILE_TYPE_DISK &&
               GetFileInformationByHandle(handle,&info) &&
               !(info.dwFileAttributes&(FILE_ATTRIBUTE_DIRECTORY|FILE_ATTRIBUTE_REPARSE_POINT));
#else
        fd=::open(sidecar.c_str(),O_RDWR|O_CREAT|O_NOFOLLOW|O_CLOEXEC|O_NONBLOCK,0600);
        struct stat state{};
        return fd>=0 && ::fstat(fd,&state)==0 && S_ISREG(state.st_mode) && ::flock(fd,LOCK_EX|LOCK_NB)==0;
#endif
    }
    // Exact bytes rather than mtime or a weak checksum. This API is intentionally bounded.
    bool read(std::string& out)const{
        std::error_code ec;
        if(!std::filesystem::is_regular_file(std::filesystem::symlink_status(target,ec))||ec)return false;
        auto n=std::filesystem::file_size(target,ec);if(ec||n>(16u<<20))return false;
        std::ifstream f(target,std::ios::binary);if(!f)return false;
        out.resize(static_cast<size_t>(n));
        if(n&&!f.read(out.data(),static_cast<std::streamsize>(n)))return false;
        return f.peek()==EOF && f.eof() && !f.bad();
    }
    bool unchanged()const{std::string bytes;return read(bytes)&&bytes==original;}
};
}
