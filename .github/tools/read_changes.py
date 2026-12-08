import sys

with open("changelog.txt") as file:
    start = False
    end = False

    for line in file:
        if line[0:2] == "##" and start is False:
            start = True
        elif line[0:2] == "##":
            end = True
        elif start is True and end is False:
            sys.stdout.write(line)
