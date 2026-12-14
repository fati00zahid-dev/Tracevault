CXX ?= g++
CXXFLAGS ?= -O2 -std=c++17 -pthread
tracevault: main.cpp httplib.h json.hpp
	$(CXX) $(CXXFLAGS) main.cpp -o $@ -lsqlite3 -lcrypto
run: tracevault
	./tracevault
