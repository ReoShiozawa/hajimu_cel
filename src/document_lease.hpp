#pragma once
#include <filesystem>
#include <algorithm>
#include <cerrno>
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
               GetFileInformationByHandle(handle,&info) && info.nNumberOfLinks==1 &&
               !(info.dwFileAttributes&(FILE_ATTRIBUTE_DIRECTORY|FILE_ATTRIBUTE_REPARSE_POINT));
#else
        fd=::open(sidecar.c_str(),O_RDWR|O_CREAT|O_NOFOLLOW|O_CLOEXEC|O_NONBLOCK,0600);
        struct stat state{};
        struct stat named{};
        return fd>=0 && ::fstat(fd,&state)==0 && S_ISREG(state.st_mode) && state.st_nlink==1 &&
               ::flock(fd,LOCK_EX|LOCK_NB)==0 && ::lstat(sidecar.c_str(),&named)==0 &&
               S_ISREG(named.st_mode) && named.st_nlink==1 && state.st_dev==named.st_dev && state.st_ino==named.st_ino;
#endif
    }
    // Exact bytes rather than mtime or a weak checksum. This API is intentionally bounded.
    bool read(std::string& out)const{
        constexpr size_t limit=16u<<20;
#ifdef _WIN32
        struct Owned {
            HANDLE h;
            ~Owned(){if(h!=INVALID_HANDLE_VALUE)CloseHandle(h);}
        };
        auto openTarget=[&](){return CreateFileW(target.c_str(),GENERIC_READ,
            FILE_SHARE_READ|FILE_SHARE_WRITE|FILE_SHARE_DELETE,nullptr,OPEN_EXISTING,
            FILE_ATTRIBUTE_NORMAL|FILE_FLAG_OPEN_REPARSE_POINT,nullptr);};
        Owned f{openTarget()};
        auto regular=[](HANDLE h,BY_HANDLE_FILE_INFORMATION& state){
            return h!=INVALID_HANDLE_VALUE && GetFileType(h)==FILE_TYPE_DISK &&
                   GetFileInformationByHandle(h,&state) && state.nNumberOfLinks==1 &&
                   !(state.dwFileAttributes&(FILE_ATTRIBUTE_DIRECTORY|FILE_ATTRIBUTE_REPARSE_POINT));
        };
        BY_HANDLE_FILE_INFORMATION before{},named{};if(!regular(f.h,before)||before.nFileSizeHigh||before.nFileSizeLow>limit)return false;
        out.resize(before.nFileSizeLow);DWORD got=0;
        if(!out.empty()&&(!ReadFile(f.h,out.data(),DWORD(out.size()),&got,nullptr)||got!=out.size()))return false;
        char extra;if(!ReadFile(f.h,&extra,1,&got,nullptr)||got)return false;
        Owned current{openTarget()};
        return regular(current.h,named) && before.dwVolumeSerialNumber==named.dwVolumeSerialNumber &&
               before.nFileIndexHigh==named.nFileIndexHigh && before.nFileIndexLow==named.nFileIndexLow &&
               before.nFileSizeHigh==named.nFileSizeHigh && before.nFileSizeLow==named.nFileSizeLow;
#else
        struct Owned{int fd;~Owned(){if(fd>=0)::close(fd);}};
        Owned f{::open(target.c_str(),O_RDONLY|O_NOFOLLOW|O_CLOEXEC|O_NONBLOCK)};
        struct stat before{},named{};
        if(f.fd<0||::fstat(f.fd,&before)!=0||!S_ISREG(before.st_mode)||before.st_nlink!=1||
           before.st_size<0||static_cast<uintmax_t>(before.st_size)>limit)return false;
        out.resize(static_cast<size_t>(before.st_size));
        auto readSome=[&](char* p,size_t n){ssize_t got;do{got=::read(f.fd,p,n);}while(got<0&&errno==EINTR);return got;};
        size_t off=0;while(off<out.size()){auto got=readSome(out.data()+off,out.size()-off);
            if(got<=0)return false;off+=static_cast<size_t>(got);}
        char extra;
        return readSome(&extra,1)==0 && ::lstat(target.c_str(),&named)==0 && S_ISREG(named.st_mode) &&
               named.st_nlink==1 && before.st_dev==named.st_dev && before.st_ino==named.st_ino && before.st_size==named.st_size;
#endif
    }
    bool unchanged()const{std::string bytes;return read(bytes)&&bytes==original;}
};
}
