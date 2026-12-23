PROGRAM = SAMPLE_200

.PHONY: all run clean

all: $(PROGRAM)

$(PROGRAM): $(PROGRAM).cbl
	cobc -x -free -o $(PROGRAM) $(PROGRAM).cbl

run: $(PROGRAM)
	./$(PROGRAM)

clean:
	rm -f $(PROGRAM) sample_200_output.dat sample_200_report.dat
