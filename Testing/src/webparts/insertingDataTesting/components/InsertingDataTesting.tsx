import * as React from 'react';
// import styles from './InsertingDataTesting.module.scss';
import type { IInsertingDataTestingProps } from './IInsertingDataTestingProps';
import { sp } from '@pnp/sp';
import '@pnp/sp/files';
import '@pnp/sp/webs';
import '@pnp/sp/items';

interface IInsertingDataTestingState {
  fullname: string;
  age: string;
  data: any;
}

export default class InsertingDataTesting extends React.Component<
  IInsertingDataTestingProps,
  IInsertingDataTestingState
> {
  constructor(props: IInsertingDataTestingProps) {
    super(props);
    this.state = {
      fullname: '',
      age: '',
      data: null,
    };
  }

  handleChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    const { id, value } = e.target;
    this.setState({
      [id]: value,
    } as Pick<IInsertingDataTestingState, keyof IInsertingDataTestingState>);
  };

  handleSubmit = async (e: React.FormEvent<HTMLFormElement>) => {
    e.preventDefault(); // Prevent page refresh
    const { fullname, age } = this.state;

    if (!fullname.trim() || !age.trim()) {
      alert('Please fill in all the fields.');
      return;
    }

    try {
      // Add data to the SharePoint list
      await sp.web.lists.getByTitle('UserData').items.add({
        Title: fullname, // Assuming "Title" is a field in your SharePoint list
        age: age,        // Assuming "age" is a field in your SharePoint list
      });

      alert('Submission successful!');

      // Clear input fields
      this.setState({
        fullname: '',
        age: '',
      });
    } catch (err) {
      console.error('Error adding data:', err);
      alert('There was an error submitting the form.');
    }
  };

  async componentDidMount(): Promise<void> {
    // Fetch data from SharePoint list
    let data1 = await sp.web.lists.getByTitle('UserData').items.select('Title', 'age','ID').get();
    this.setState({
      data: data1,
    });
    console.log(data1)
  }
  async remove(curr: number): Promise<void> {
    console.log(typeof curr)
    try {
      await sp.web.lists.getByTitle("UserData").items.getById(curr).delete()
      // sp.web.lists.getByTitle("UserData").items.select("Id").get().then(items => {
      //   console.log("Available items:", items);
      // });
      // console.log(deleteItem)
      alert('Successfully Delete')
      // console.log(deleteItem)
    } catch (error) {
      console.log(error)
    }

  }

  render(): React.ReactElement<IInsertingDataTestingProps> {
    const { fullname, age } = this.state;
console.log(this.state.data)
    return (
      <div>
        <form onSubmit={this.handleSubmit}>
          <input
            type="text"
            id="fullname"
            placeholder="Please Enter Your Name"
            value={fullname}
            onChange={this.handleChange}
          />
          <br />
          <input
            type="text"
            id="age"
            placeholder="Please Enter Age"
            value={age}
            onChange={this.handleChange}
          />
          <br />
          <input type="submit" value="Submit" />
        </form>

        <div>
          {this.state.data ? (
            <table>
              <thead>
                <tr>
                  <th>Title</th>
                  <th>Age</th>
                </tr>
              </thead>
              <tbody>
                {this.state.data.map((curr:any, index: number) => (
                  <tr key={curr.ID}>
                    <td>{curr.Title}</td> {/* Assuming 'Title' is the field name */}
                    <td>{curr.age}</td>
                    <td><button onClick={() => this.remove(curr.ID)}>del</button></td>
                    {/* Assuming 'age' is the field name */}
                  </tr>
                ))}
              </tbody>
            </table>
          ) : (
            <p>Data Not Found</p>
          )}
        </div>
      </div>
    );
  }
}
