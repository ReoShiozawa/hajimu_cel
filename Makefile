# =============================================================================
# jp_cel — はじむ言語用 Excel / xlsx 操作プラグイン
# =============================================================================

PLUGIN_NAME = jp_cel
BUILD_DIR   = build
OUTPUT      = $(BUILD_DIR)/$(PLUGIN_NAME).hjp

ifeq ($(OS),Windows_NT)
    INSTALL_DIR := $(USERPROFILE)/.hajimu/plugins
    NCPU        := $(NUMBER_OF_PROCESSORS)
else
    INSTALL_DIR := $(HOME)/.hajimu/plugins
    NCPU        := $(shell sysctl -n hw.ncpu 2>/dev/null || nproc 2>/dev/null || echo 4)
endif

ifndef HAJIMU_INCLUDE
    HAJIMU_INCLUDE := $(shell \
        if [ -d "../../jp/include" ]; then echo "../../jp/include"; \
        elif [ -d "../jp/include" ]; then echo "../jp/include"; \
        elif [ -d "/usr/local/include/hajimu" ]; then echo "/usr/local/include/hajimu"; \
        else echo "include"; fi)
endif

CMAKE_FLAGS = -DCMAKE_BUILD_TYPE=Release -Wno-dev -DHAJIMU_INCLUDE_DIR=$(HAJIMU_INCLUDE)

.PHONY: all clean test install uninstall

all: $(OUTPUT)

$(OUTPUT): CMakeLists.txt src/cel.cpp src/staged_output.hpp src/document_lease.hpp src/plugin.cpp include/jp_cel/cel.hpp
	cmake -S . -B $(BUILD_DIR) $(CMAKE_FLAGS)
	cmake --build $(BUILD_DIR) -j$(NCPU)
	@echo "ビルド完了: $(OUTPUT)"

test:
	cmake -S . -B $(BUILD_DIR) $(CMAKE_FLAGS) -DBUILD_TESTS=ON
	cmake --build $(BUILD_DIR) -j$(NCPU)
	ctest --test-dir $(BUILD_DIR) --output-on-failure

clean:
ifeq ($(OS),Windows_NT)
	-rmdir /S /Q $(BUILD_DIR) 2>NUL
else
	rm -rf $(BUILD_DIR)
endif
	@echo "クリーン完了"

install: all
ifeq ($(OS),Windows_NT)
	if not exist "$(INSTALL_DIR)\$(PLUGIN_NAME)" mkdir "$(INSTALL_DIR)\$(PLUGIN_NAME)"
	copy /Y hajimu.json "$(INSTALL_DIR)\$(PLUGIN_NAME)"
	copy /Y $(OUTPUT) "$(INSTALL_DIR)\$(PLUGIN_NAME)"
else
	@mkdir -p $(INSTALL_DIR)/$(PLUGIN_NAME)
	cp hajimu.json $(INSTALL_DIR)/$(PLUGIN_NAME)/
	cp $(OUTPUT) $(INSTALL_DIR)/$(PLUGIN_NAME)/
endif
	@echo "インストール完了: $(INSTALL_DIR)/$(PLUGIN_NAME)/"

uninstall:
ifeq ($(OS),Windows_NT)
	-rmdir /S /Q "$(INSTALL_DIR)\$(PLUGIN_NAME)" 2>NUL
else
	rm -rf $(INSTALL_DIR)/$(PLUGIN_NAME)
endif
	@echo "アンインストール完了"
