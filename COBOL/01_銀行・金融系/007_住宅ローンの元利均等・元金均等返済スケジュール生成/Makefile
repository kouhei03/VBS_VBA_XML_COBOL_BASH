PROGRAM = SAMPLE_007

.PHONY: all run clean

all: $(PROGRAM)

$(PROGRAM): $(PROGRAM).cbl
	cobc -x -free -o $(PROGRAM) $(PROGRAM).cbl

run: $(PROGRAM)
	./$(PROGRAM)

clean:
	rm -f $(PROGRAM) sample_007_output.dat sample_007_report.dat
