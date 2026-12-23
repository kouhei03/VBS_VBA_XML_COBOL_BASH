PROGRAM = SAMPLE_034

.PHONY: all run clean

all: $(PROGRAM)

$(PROGRAM): $(PROGRAM).cbl
	cobc -x -free -o $(PROGRAM) $(PROGRAM).cbl

run: $(PROGRAM)
	./$(PROGRAM)

clean:
	rm -f $(PROGRAM) sample_034_output.dat sample_034_report.dat
