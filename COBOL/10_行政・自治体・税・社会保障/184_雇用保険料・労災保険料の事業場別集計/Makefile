PROGRAM = SAMPLE_184

.PHONY: all run clean

all: $(PROGRAM)

$(PROGRAM): $(PROGRAM).cbl
	cobc -x -free -o $(PROGRAM) $(PROGRAM).cbl

run: $(PROGRAM)
	./$(PROGRAM)

clean:
	rm -f $(PROGRAM) sample_184_output.dat sample_184_report.dat
