CC = gcc
CFLAGS = -O3 -DNDEBUG -Wall -Wextra -march=native -flto
LDFLAGS = -lz
TARGET = xlsx_to_tsv
SOURCES = xlsx_to_tsv.c filter.c

.PHONY: all clean test

all: $(TARGET)

$(TARGET): $(SOURCES) miniz.h filter.h
	$(CC) $(CFLAGS) -o $(TARGET) $(SOURCES) $(LDFLAGS)

clean:
	rm -f $(TARGET)

test: $(TARGET)
	@python3 tests/run_tests.py ./$(TARGET)

install: $(TARGET)
	cp $(TARGET) /usr/local/bin/

.PHONY: help
help:
	@echo "Available targets:"
	@echo "  all     - Build the xlsx_to_tsv converter"
	@echo "  clean   - Remove built files"
	@echo "  test    - Build and run regression tests"
	@echo "  install - Install to /usr/local/bin"
	@echo "  help    - Show this help message" 
